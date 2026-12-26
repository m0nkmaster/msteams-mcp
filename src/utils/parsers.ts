/**
 * Pure parsing functions for Teams API responses.
 *
 * This barrel module re-exports all parser submodules for backward compatibility.
 * Implementations are split into focused submodules:
 * - parsers-html: HTML stripping, link extraction, escaping
 * - parsers-markdown: Markdown to Teams HTML conversion
 * - parsers-mentions: Mentions in received messages
 * - parsers-identifiers: Message links, conversation types, ID extraction, timestamps
 * - parsers-search: Teams message and email search result parsing
 * - parsers-people: People search, JWT profiles, token status
 * - parsers-files: File attachments in received messages
 * - parsers-channels: Channel and team list parsing
 * - parsers-chats: Chat search results (Substrate suggestions)
 * - parsers-virtual: Virtual conversation messages and transcript formatting
 * - parsers-reactions: Emoji reaction parsing from raw messages
 * - parsers-system: System messages (members, topic, calls) as readable text
 */

export { extractLinks, stripHtml, escapeHtmlChars, sanitizeLinkUrl, type ExtractedLink } from './parsers-html.js';
export { markdownToTeamsHtml, hasMarkdownFormatting } from './parsers-markdown.js';
export { parseMentions, type MessageMention } from './parsers-mentions.js';
export {
  getConversationType,
  buildMessageLink,
  parseTeamsMessageUrl,
  extractMessageTimestamp,
  extractActivityTimestamp,
  decodeBase64Guid,
  extractObjectId,
  extractSenderMri,
  buildOneOnOneConversationId,
  type MessageLinkOptions,
  type LinkContext,
  type ParsedMessageUrl,
} from './parsers-identifiers.js';
export {
  parseV2Result,
  parseSearchResults,
  classifyEmailType,
  parseEmailResult,
  parseEmailSearchResults,
  normalizeEmailQuery,
  normalizeTeamsQuery,
  parseGraphEmail,
  htmlToEmailText,
} from './parsers-search.js';
export {
  parsePersonSuggestion,
  parsePeopleResults,
  parseJwtProfile,
  calculateTokenStatus,
  type PersonSearchResult,
  type UserProfile,
} from './parsers-people.js';
export { parseMessageFiles, type MessageFile } from './parsers-files.js';
export {
  parseChannelSuggestion,
  parseChannelResults,
  parseTeamsList,
  filterChannelsByName,
  type ChannelSearchResult,
  type TeamWithChannels,
} from './parsers-channels.js';
export {
  parseChatSuggestion,
  parseChatResults,
  type ChatSearchResult,
} from './parsers-chats.js';
export {
  parseVirtualConversationMessage,
  formatTranscriptText,
  parseVttTranscript,
  type VirtualConversationItem,
  type TranscriptEntry,
} from './parsers-virtual.js';
export {
  parseReactions,
  type Reaction,
  type ReactionSummary,
  type ParsedReactions,
} from './parsers-reactions.js';
export {
  parseSystemMessage,
  systemEventMris,
  describeSystemEvent,
  type SystemEvent,
} from './parsers-system.js';
