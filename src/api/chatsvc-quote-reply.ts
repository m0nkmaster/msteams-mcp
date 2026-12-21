/**
 * Quote-replies: answering one message with a quote of it, the way the Teams
 * client does when you choose Reply on a message in a chat.
 *
 * The client puts a Skype "Reply" blockquote (author, time and a short preview
 * of the quoted message) before the new text, and lists the quoted message in
 * `properties.qtdMsgs`. chatsvc then checks the reference and stores a
 * `validationResult` for it.
 */

import { httpRequest } from '../utils/http.js';
import { CHATSVC_API, getSkypeAuthHeaders } from '../utils/api-config.js';
import { requireMessageAuthWithConfig } from '../utils/auth-guards.js';
import { ErrorCode, createError } from '../types/errors.js';
import { type Result, ok, err } from '../types/result.js';
import { escapeHtmlChars, stripHtml } from '../utils/parsers.js';
import type { RawChatsvcMessage } from '../types/api-responses.js';

/** The Teams client cuts the quote preview at this many characters, ending in "…". */
export const QUOTE_PREVIEW_MAX_CHARS = 200;

/** One entry of `properties.qtdMsgs`, as the Teams client sends it. */
export interface QuotedMessageReference {
  messageId: number;
  sender: string;
  time: number;
}

/** What a quote-reply adds to the message being sent. */
export interface QuoteReply {
  /** The blockquote to put before the message HTML. */
  html: string;
  /** The entry for `properties.qtdMsgs`. */
  reference: QuotedMessageReference;
}

/** A quote that the quoted message itself starts with (a reply to a reply). */
const REPLY_QUOTE = /<blockquote\b[^>]*\bitemtype\s*=\s*["']https?:\/\/schema\.skype\.com\/Reply["'][^>]*>[\s\S]*?<\/blockquote>/i;

/** chatsvc sends `from` as a contacts URL ending in the MRI; keep only the MRI. */
function senderMri(from: string | undefined): string {
  if (!from) return '';
  const marker = '/contacts/';
  const index = from.lastIndexOf(marker);
  return index === -1 ? from : from.substring(index + marker.length);
}

/** The quoted text as the Teams client shows it: one line, without its own quote, cut at 200 characters. */
function quotePreview(html: string): string {
  const chars = Array.from(stripHtml(html.replace(REPLY_QUOTE, '')));
  return chars.length > QUOTE_PREVIEW_MAX_CHARS
    ? `${chars.slice(0, QUOTE_PREVIEW_MAX_CHARS - 1).join('')}…`
    : chars.join('');
}

/**
 * Builds the quote of a chatsvc message. Returns undefined for what Teams
 * cannot quote: a system event, or a message without a numeric ID or a sender.
 */
export function buildQuoteReply(message: RawChatsvcMessage): QuoteReply | undefined {
  const id = message.id ?? '';
  const sender = senderMri(message.from);
  const isChatMessage = /^(Text|RichText)/.test(message.messagetype ?? 'Text');
  if (!isChatMessage || !/^\d+$/.test(id) || !sender) return undefined;

  const name = message.imdisplayname || message.displayName || '';
  const html =
    `<blockquote itemscope itemtype="http://schema.skype.com/Reply" itemid="${id}">` +
    `<strong itemprop="mri" itemid="${escapeHtmlChars(sender)}">${escapeHtmlChars(name)}</strong>` +
    `<span itemprop="time" itemid="${id}"></span>` +
    `<p itemprop="preview">${escapeHtmlChars(quotePreview(message.content ?? ''))}</p>` +
    `</blockquote>`;

  // Message IDs are the arrival time in ms, which is also the quote's time.
  return { html, reference: { messageId: Number(id), sender, time: Number(id) } };
}

/**
 * The HTML of a quote-reply: the quote, then the reply. A plain-text reply
 * (messagetype `Text`) is escaped into a paragraph, keeping its line breaks.
 */
export function withQuote(quote: QuoteReply, content: string, messagetype: string): string {
  const reply = messagetype === 'Text'
    ? `<p>${escapeHtmlChars(content).replace(/\r?\n/g, '<br>')}</p>`
    : content;
  return quote.html + reply;
}

/** Reads a message of the conversation and builds its quote. */
export async function fetchQuoteReply(
  conversationId: string,
  messageId: string
): Promise<Result<QuoteReply>> {
  const authResult = requireMessageAuthWithConfig();
  if (!authResult.ok) {
    return authResult;
  }
  const { auth, region, baseUrl } = authResult.value;

  const response = await httpRequest<RawChatsvcMessage>(
    CHATSVC_API.singleMessage(region, conversationId, messageId, baseUrl),
    {
      method: 'GET',
      headers: getSkypeAuthHeaders(auth.skypeToken, auth.authToken, baseUrl),
    }
  );
  if (!response.ok) {
    return err({
      ...response.error,
      message: `Could not read message ${messageId} to quote it: ${response.error.message}`,
    });
  }

  const message = response.value.data;
  if (message.properties?.deletetime) {
    return err(createError(ErrorCode.INVALID_INPUT, `Message ${messageId} was deleted, so it cannot be quoted.`));
  }
  const quote = buildQuoteReply(message);
  if (!quote) {
    return err(createError(ErrorCode.INVALID_INPUT, `Message ${messageId} cannot be quoted: only messages that people sent can be.`));
  }
  return ok(quote);
}
