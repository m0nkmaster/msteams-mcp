/**
 * Search result and email result parsing from Substrate API responses.
 */

import type { TeamsSearchResult, EmailSearchResult, EmailDetail, EmailType } from '../types/teams.js';
import type { RawGraphMessage, RawGraphRecipient } from '../types/api-responses.js';
import { MIN_CONTENT_LENGTH } from '../constants.js';
import { extractLinks, stripHtml, decodeHtmlEntities } from './parsers-html.js';
import { extractMessageTimestamp, buildMessageLink, type LinkContext } from './parsers-identifiers.js';

/**
 * Parses a v2 query result item into a search result.
 */
export function parseV2Result(item: Record<string, unknown>, linkContext?: LinkContext): TeamsSearchResult | null {
  const content = item.HitHighlightedSummary as string || 
                  item.Summary as string || 
                  '';
  
  if (content.length < MIN_CONTENT_LENGTH) return null;

  const id = item.Id as string || 
             item.ReferenceId as string || 
             `v2-${crypto.randomUUID()}`;

  // Extract links before stripping HTML
  const links = extractLinks(content);
  const cleanContent = stripHtml(content);

  const source = item.Source as Record<string, unknown> | undefined;

  // Extract conversationId from extension fields or source properties
  // For channel threaded replies, we want the thread ID (ClientThreadId) not the channel ID
  let conversationId: string | undefined;
  if (source) {
    // Check ClientThreadId first - this is the specific thread for channel replies
    // Using this ensures the deep link goes to the correct thread context
    const clientThreadId = source.ClientThreadId;
    if (typeof clientThreadId === 'string' && clientThreadId.length > 0) {
      conversationId = clientThreadId;
    }
    
    // Fallback to Extensions.SkypeGroupId (the channel ID)
    if (!conversationId) {
      const extensions = source.Extensions as Record<string, unknown> | undefined;
      if (extensions) {
        const extId = extensions.SkypeSpaces_ConversationPost_Extension_SkypeGroupId;
        if (typeof extId === 'string' && extId.length > 0) {
          conversationId = extId;
        }
      }
    }
    
    // Fallback to ClientConversationId (strip ;messageid= suffix if present)
    if (!conversationId) {
      const clientConvId = source.ClientConversationId;
      if (typeof clientConvId === 'string' && clientConvId.length > 0) {
        conversationId = clientConvId.split(';')[0];
      }
    }
  }

  // Note: The API returns DateTimeReceived, DateTimeSent, DateTimeCreated (not ReceivedTime/CreatedDateTime)
  const timestamp = source?.DateTimeReceived as string || 
                    source?.DateTimeSent as string || 
                    source?.DateTimeCreated as string ||
                    source?.ReceivedTime as string ||  // Legacy fallback
                    source?.CreatedDateTime as string; // Legacy fallback
  
  // Extract message timestamp - used for both deep links and thread replies
  const messageTimestamp = extractMessageTimestamp(source, timestamp);
  
  // Extract parent message ID from ClientConversationId for thread replies
  // Format: "19:xxx@thread.tacv2;messageid=1769237777958"
  // If the messageid differs from the message's own timestamp, it's a thread reply
  let parentMessageId: string | undefined;
  if (source) {
    const clientConvId = source.ClientConversationId as string | undefined;
    if (clientConvId?.includes(';messageid=')) {
      const match = clientConvId.match(/;messageid=(\d+)/);
      if (match) {
        parentMessageId = match[1];
      }
    }
  }
  
  // Build message link if we have the required data
  let messageLink: string | undefined;
  if (conversationId && messageTimestamp) {
    messageLink = buildMessageLink({
      conversationId,
      messageId: messageTimestamp,
      tenantId: linkContext?.tenantId,
      parentMessageId,
      teamsBaseUrl: linkContext?.teamsBaseUrl,
    });
  }

  return {
    id,
    type: 'message',
    content: cleanContent,
    sender: source?.From as string || source?.Sender as string,
    timestamp,
    channelName: source?.ChannelName as string || source?.Topic as string,
    teamName: source?.TeamName as string || source?.GroupName as string,
    conversationId,
    // Use the timestamp as messageId (required for thread replies)
    // Fallback to ReferenceId if timestamp extraction fails
    messageId: messageTimestamp || item.ReferenceId as string,
    messageLink,
    links: links.length > 0 ? links : undefined,
  };
}

/**
 * Parses the pagination result from a search API response.
 * 
 * @param entitySets - Raw EntitySets array from API response
 * @returns Parsed results and total count if available
 */
export function parseSearchResults(
  entitySets: unknown[] | undefined,
  linkContext?: LinkContext,
  options?: { members?: Set<string>; limit: number }
): { results: TeamsSearchResult[]; total?: number; examined: number; moreInPage: boolean; moreAvailable?: boolean } {
  const results: TeamsSearchResult[] = [];
  let examined = 0;
  let total: number | undefined;
  let moreAvailable: boolean | undefined;

  if (!Array.isArray(entitySets)) {
    return { results, total, examined, moreInPage: false };
  }

  for (const entitySet of entitySets) {
    const es = entitySet as Record<string, unknown>;
    const resultSets = es.ResultSets as unknown[] | undefined;
    
    if (Array.isArray(resultSets)) {
      for (const resultSet of resultSets) {
        const rs = resultSet as Record<string, unknown>;
        
        // Try to get total
        const rsTotal = rs.Total ?? rs.TotalCount ?? rs.TotalEstimate;
        if (typeof rsTotal === 'number') {
          total = rsTotal;
        }
        if (typeof rs.MoreResultsAvailable === 'boolean') {
          moreAvailable = rs.MoreResultsAvailable;
        }
        
        const items = rs.Results as unknown[] | undefined;
        if (Array.isArray(items)) {
          for (const item of items) {
            if (options && results.length >= options.limit) return { results, total, examined, moreInPage: true };
            examined++;
            const parsed = parseV2Result(item as Record<string, unknown>, linkContext);
            if (!parsed) continue;
            if (options?.members) {
              const source = (item as Record<string, unknown>).Source as Record<string, unknown> | undefined;
              // Thread replies can have a different ClientThreadId from their parent channel.
              const parent = source?.ClientConversationId;
              const extensions = source?.Extensions as Record<string, unknown> | undefined;
              const group = extensions?.SkypeSpaces_ConversationPost_Extension_SkypeGroupId;
              const id = (typeof parent === 'string' && parent.split(';')[0]) ||
                (typeof group === 'string' && group) || parsed.conversationId;
              if (!id || !options.members.has(id)) continue;
            }
            results.push(parsed);
          }
        }
      }
    }
  }

  return { results, total, examined, moreInPage: false, moreAvailable };
}

// ─────────────────────────────────────────────────────────────────────────────
// Email Parsing
// ─────────────────────────────────────────────────────────────────────────────

/** Subject prefixes that indicate calendar responses (case-insensitive). */
const CALENDAR_RESPONSE_PREFIXES = [
  'accepted:',
  'declined:',
  'tentative:',
];

/** Subject prefixes of the mail an organiser sends when a meeting is cancelled (case-insensitive). */
const CALENDAR_CANCELLATION_PREFIXES = [
  'canceled:',
  'cancelled:',
];

/** Subject prefixes that indicate automated notifications (case-insensitive). */
const NOTIFICATION_PREFIXES = [
  'automatic reply:',
  'auto-reply:',
  'out of office:',
];

/**
 * Classifies an email result based on its subject line.
 */
export function classifyEmailType(subject: string): EmailType {
  const lower = subject.toLowerCase().trimStart();
  for (const prefix of CALENDAR_RESPONSE_PREFIXES) {
    if (lower.startsWith(prefix)) return 'calendar-response';
  }
  for (const prefix of CALENDAR_CANCELLATION_PREFIXES) {
    if (lower.startsWith(prefix)) return 'calendar-cancellation';
  }
  for (const prefix of NOTIFICATION_PREFIXES) {
    if (lower.startsWith(prefix)) return 'notification';
  }
  return 'email';
}

/**
 * Parses a single email result from the Substrate v2 query API response.
 * 
 * Email results have a different structure to Teams message results:
 * - Subject is a top-level field
 * - From/To/Cc are structured address objects
 * - Body preview is in HitHighlightedSummary or Preview
 */
export function parseEmailResult(item: Record<string, unknown>): EmailSearchResult | null {
  const source = item.Source as Record<string, unknown> | undefined;

  // Subject from top-level or source
  const subject = item.Subject as string
    || source?.Subject as string
    || '';

  // Preview/body snippet
  const rawPreview = item.HitHighlightedSummary as string
    || item.Summary as string
    || source?.Preview as string
    || '';

  const links = extractLinks(rawPreview);
  const preview = stripHtml(rawPreview);

  // Skip results with no meaningful content
  if (!subject && preview.length < MIN_CONTENT_LENGTH) return null;

  // Graph's REST id (what teams_get_email needs) is the EWS-format Id made
  // URL-safe; Substrate returns it as ItemRestId, so derive it only as a fallback.
  const itemRestId = source?.ItemRestId;
  const id = (typeof itemRestId === 'string' && itemRestId.length > 0 ? itemRestId : undefined)
    || (item.Id as string | undefined)?.replace(/\//g, '-').replace(/\+/g, '_')
    || item.ReferenceId as string
    || `email-${Date.now()}`;

  // Sender info — Substrate returns From as a structured object or string
  let sender = '';
  let senderEmail: string | undefined;
  const from = source?.From as Record<string, unknown> | string | undefined;
  if (typeof from === 'string') {
    sender = from;
  } else if (from) {
    const emailAddress = from.EmailAddress as Record<string, unknown> | undefined;
    if (emailAddress) {
      sender = emailAddress.Name as string || '';
      senderEmail = emailAddress.Address as string | undefined;
    } else {
      sender = from.Name as string || from.DisplayName as string || '';
      senderEmail = from.Address as string || from.EmailAddress as string | undefined;
    }
  }
  // Fallback to flat fields
  if (!sender) {
    sender = source?.FromName as string || source?.Sender as string || '';
  }
  if (!senderEmail) {
    senderEmail = source?.FromAddress as string || source?.SenderSmtpAddress as string || undefined;
  }

  // Timestamp
  const receivedAt = source?.DateTimeReceived as string
    || source?.DateTimeSent as string
    || source?.ReceivedTime as string
    || undefined;

  // Attachments
  let hasAttachments: boolean | undefined;
  if (typeof source?.HasAttachments === 'boolean') {
    hasAttachments = source.HasAttachments;
  } else if (typeof source?.HasAttachment === 'boolean') {
    hasAttachments = source.HasAttachment;
  }

  // Importance
  const importance = source?.Importance as string || undefined;

  // Read status
  const isRead = typeof source?.IsRead === 'boolean' ? source.IsRead as boolean : undefined;

  // Recipients
  const toRecipients = parseRecipients(source?.ToRecipients ?? source?.DisplayTo);
  const ccRecipients = parseRecipients(source?.CcRecipients ?? source?.DisplayCc);

  // Web link
  const webLink = source?.WebLink as string
    || source?.OwaLink as string
    || undefined;

  // Conversation ID (email thread) — can be a string or {Id: string} object
  let conversationId: string | undefined;
  const rawConvId = source?.ConversationId;
  if (typeof rawConvId === 'string') {
    conversationId = rawConvId;
  } else if (rawConvId && typeof rawConvId === 'object') {
    conversationId = (rawConvId as Record<string, unknown>).Id as string | undefined;
  }
  if (!conversationId) {
    conversationId = source?.InternetMessageId as string || undefined;
  }

  return {
    id,
    emailType: classifyEmailType(subject),
    subject,
    sender,
    senderEmail,
    preview,
    receivedAt,
    hasAttachments,
    importance,
    isRead,
    toRecipients,
    ccRecipients,
    webLink,
    conversationId,
    links: links.length > 0 ? links : undefined,
  };
}

/**
 * Parses recipient fields from Substrate email results.
 * 
 * Recipients can be:
 * - A string (e.g., "John Smith; Jane Doe")
 * - An array of objects with Name/Address fields
 * - undefined
 */
function parseRecipients(recipients: unknown): string[] | undefined {
  if (!recipients) return undefined;

  if (typeof recipients === 'string') {
    // Semicolon-separated display names
    const parsed = recipients.split(';').map(r => r.trim()).filter(Boolean);
    return parsed.length > 0 ? parsed : undefined;
  }

  if (Array.isArray(recipients)) {
    const parsed: string[] = [];
    for (const r of recipients) {
      const recipient = r as Record<string, unknown>;
      const emailAddress = recipient.EmailAddress as Record<string, unknown> | undefined;
      if (emailAddress) {
        const name = emailAddress.Name as string;
        const address = emailAddress.Address as string;
        const display = name || address;
        if (display) parsed.push(display);
      } else {
        const name = recipient.Name as string || recipient.DisplayName as string;
        const address = recipient.Address as string || recipient.EmailAddress as string;
        const display = name || address;
        if (display) parsed.push(display);
      }
    }
    return parsed.length > 0 ? parsed : undefined;
  }

  return undefined;
}

const READ_STATUS_OPERATOR = /(^|[\s(])is:(unread|read)(?=$|[\s)])/gi;

/**
 * Rewrites Outlook's `is:unread` / `is:read` into the `isread:` property
 * Substrate filters on. Substrate returns nothing for `is:unread` and treats
 * `is:read` as the word "read", but `isread:false` / `isread:true` work.
 * Text inside double quotes is left as it is.
 */
export function normalizeEmailQuery(query: string): string {
  return replaceOutsideQuotes(query, READ_STATUS_OPERATOR, status =>
    `isread:${status === 'unread' ? 'false' : 'true'}`);
}

const MESSAGE_TYPE_OPERATOR = /(^|[\s(])is:(message|channel|chat|meeting)s?(?=$|[\s)])/gi;

/** chatsvc thread types behind each `is:` operator; `space` is a team's General channel. */
const THREAD_TYPES: Record<string, string> = {
  channel: 'topic OR space',
  chat: 'chat',
  meeting: 'meeting',
  message: 'topic OR space OR chat OR meeting',
};

/**
 * Rewrites `is:Channels`, `is:Chats`, `is:Meetings` and `is:Messages` into the
 * thread type property that the Teams client filters on. Substrate does not
 * know these operators: any `is:` term returns nothing. Text inside double
 * quotes is left as it is.
 */
export function normalizeTeamsQuery(query: string): string {
  return replaceOutsideQuotes(query, MESSAGE_TYPE_OPERATOR, type =>
    `(Extension_SkypeSpaces_ConversationPost_Extension_ThreadType_String:(${THREAD_TYPES[type]}))`);
}

/** Replaces an operator (groups: what comes before it, its value) outside double quotes. */
function replaceOutsideQuotes(query: string, operator: RegExp, replace: (value: string) => string): string {
  return query
    .split(/("[^"]*")/)
    .map((part, index) => index % 2 === 1
      ? part
      : part.replace(operator, (_match, lead: string, value: string) => lead + replace(value.toLowerCase())))
    .join('');
}

/**
 * Parses email search results from the Substrate v2 query API response.
 * 
 * Same EntitySets/ResultSets structure as Teams message search, but
 * items are email messages with different fields.
 * 
 * By default, calendar responses (Accepted/Declined/Tentative) are filtered
 * out. Set `excludeCalendarResponses: false` to include them. Cancellations
 * are kept: they are news from the organiser, not an answer to an invite.
 * `examined` counts every item Substrate returned, filtered or not, and
 * `moreAvailable` is Substrate's own `MoreResultsAvailable` flag.
 */
export function parseEmailSearchResults(
  entitySets: unknown[] | undefined,
  options: { excludeCalendarResponses?: boolean } = {},
): { results: EmailSearchResult[]; total?: number; filteredCount?: number; examined: number; moreAvailable?: boolean } {
  const excludeCalendar = options.excludeCalendarResponses ?? true;
  const results: EmailSearchResult[] = [];
  let total: number | undefined;
  let filteredCount = 0;
  let examined = 0;
  let moreAvailable: boolean | undefined;

  if (!Array.isArray(entitySets)) {
    return { results, total, examined };
  }

  for (const entitySet of entitySets) {
    const es = entitySet as Record<string, unknown>;
    const resultSets = es.ResultSets as unknown[] | undefined;

    if (Array.isArray(resultSets)) {
      for (const resultSet of resultSets) {
        const rs = resultSet as Record<string, unknown>;

        const rsTotal = rs.Total ?? rs.TotalCount ?? rs.TotalEstimate;
        if (typeof rsTotal === 'number') {
          total = rsTotal;
        }
        if (typeof rs.MoreResultsAvailable === 'boolean') {
          moreAvailable = rs.MoreResultsAvailable;
        }

        const items = rs.Results as unknown[] | undefined;
        if (Array.isArray(items)) {
          for (const item of items) {
            examined++;
            const parsed = parseEmailResult(item as Record<string, unknown>);
            if (parsed) {
              if (excludeCalendar && parsed.emailType === 'calendar-response') {
                filteredCount++;
              } else {
                results.push(parsed);
              }
            }
          }
        }
      }
    }
  }

  return { results, total, filteredCount: filteredCount > 0 ? filteredCount : undefined, examined, moreAvailable };
}

// ─────────────────────────────────────────────────────────────────────────────
// Graph Email Parsing
// ─────────────────────────────────────────────────────────────────────────────

/**
 * Converts Outlook HTML to readable plain text.
 *
 * `stripHtml` collapses all whitespace, which turns a multi-paragraph email
 * into one dense line — so block-level breaks are converted to newlines first.
 * Comments (including Outlook `<!--[if mso]>` blocks) and style/script/head
 * contents are removed outright.
 */
export function htmlToEmailText(html: string): string {
  const withoutTags = html
    .replace(/<!--[\s\S]*?-->/g, '')
    .replace(/<(style|script|head)\b[\s\S]*?<\/\1>/gi, '')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(p|div|li|tr|h[1-6])\s*>/gi, '\n')
    .replace(/<[^>]*>/g, ' ');
  return decodeHtmlEntities(withoutTags)
    .replace(/[^\S\n]+/g, ' ')
    .replace(/ *\n */g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

/** Formats a Graph recipient as "Name <address>", or just the address. */
function formatRecipient(recipient: RawGraphRecipient): string | undefined {
  const address = recipient.emailAddress?.address;
  const name = recipient.emailAddress?.name;
  if (name && address) return `${name} <${address}>`;
  return address || name || undefined;
}

function formatRecipients(recipients: RawGraphRecipient[] | undefined): string[] | undefined {
  if (!Array.isArray(recipients)) return undefined;
  const parsed = recipients.map(formatRecipient).filter((r): r is string => !!r);
  return parsed.length > 0 ? parsed : undefined;
}

/**
 * Parses a Microsoft Graph /me/messages/{id} response into an EmailDetail,
 * with HTML bodies converted to readable plain text (links listed separately).
 */
export function parseGraphEmail(raw: RawGraphMessage): EmailDetail {
  const subject = raw.subject ?? '';
  const bodyContent = raw.body?.content ?? '';
  const bodyIsHtml = raw.body?.contentType?.toLowerCase() !== 'text';
  const body = bodyIsHtml ? htmlToEmailText(bodyContent) : bodyContent;

  const senderAddress = raw.from?.emailAddress ?? raw.sender?.emailAddress;
  const links = bodyIsHtml ? extractLinks(bodyContent) : [];

  const attachments = (raw.attachments ?? [])
    .filter(a => !a.isInline)
    .map(a => ({ name: a.name ?? '', contentType: a.contentType, size: a.size }));

  return {
    id: raw.id ?? '',
    subject,
    sender: senderAddress?.name ?? '',
    senderEmail: senderAddress?.address,
    toRecipients: formatRecipients(raw.toRecipients),
    ccRecipients: formatRecipients(raw.ccRecipients),
    bccRecipients: formatRecipients(raw.bccRecipients),
    sentAt: raw.sentDateTime,
    receivedAt: raw.receivedDateTime,
    importance: raw.importance,
    isRead: raw.isRead,
    webLink: raw.webLink,
    conversationId: raw.conversationId,
    internetMessageId: raw.internetMessageId,
    emailType: classifyEmailType(subject),
    body,
    links: links.length > 0 ? links : undefined,
    attachments: attachments.length > 0 ? attachments : undefined,
  };
}
