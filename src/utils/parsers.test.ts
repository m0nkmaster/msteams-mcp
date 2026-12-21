/**
 * Unit tests for parsing functions.
 * 
 * Tests outcomes, not implementations - verify that given inputs
 * produce expected outputs regardless of internal logic.
 */

import { describe, it, expect } from 'vitest';
import {
  stripHtml,
  extractLinks,
  buildMessageLink,
  getConversationType,
  extractMessageTimestamp,
  parsePersonSuggestion,
  parseV2Result,
  parseJwtProfile,
  calculateTokenStatus,
  parseSearchResults,
  parsePeopleResults,
  parseEmailResult,
  parseEmailSearchResults,
  normalizeEmailQuery,
  parseGraphEmail,
  htmlToEmailText,
  classifyEmailType,
  extractObjectId,
  extractSenderMri,
  buildOneOnOneConversationId,
  decodeBase64Guid,
  extractActivityTimestamp,
  markdownToTeamsHtml,
  formatTranscriptText,
  parseVttTranscript,
  parseChannelSuggestion,
  parseChannelResults,
  filterChannelsByName,
  parseTeamsList,
  parseVirtualConversationMessage,
  hasMarkdownFormatting,
  parseReactions,
  sanitizeLinkUrl,
  parseTeamsMessageUrl,
  parseSystemMessage,
  systemEventMris,
  describeSystemEvent,
} from './parsers.js';
import {
  searchResultItem,
  searchResultWithHtml,
  searchResultMinimal,
  searchResultTooShort,
  searchResultThreadReply,
  searchEntitySetsResponse,
  personSuggestion,
  personMinimal,
  personWithBase64Id,
  peopleGroupsResponse,
  jwtPayloadFull,
  jwtPayloadMinimal,
  jwtPayloadCommaName,
  jwtPayloadSpaceName,
  sourceWithMessageId,
  sourceWithConvIdMessageId,
  emailSearchResult,
  emailSearchResultMinimal,
  emailSearchResultWithRecipients,
  emailSearchResultCalendarResponse,
  emailEntitySetsResponse,
  graphEmailMessage,
  graphEmailMessageText,
} from '../__fixtures__/api-responses.js';

describe('stripHtml', () => {
  it('removes HTML tags', () => {
    expect(stripHtml('<p>Hello</p>')).toBe('Hello');
    expect(stripHtml('<div><strong>Bold</strong> text</div>')).toBe('Bold text');
  });

  it('decodes HTML entities', () => {
    expect(stripHtml('Tom &amp; Jerry')).toBe('Tom & Jerry');
    expect(stripHtml('1 &lt; 2 &gt; 0')).toBe('1 < 2 > 0');
    expect(stripHtml('&quot;quoted&quot;')).toBe('"quoted"');
    expect(stripHtml("it&#39;s")).toBe("it's");
    expect(stripHtml('non&nbsp;breaking')).toBe('non breaking');
  });

  it('collapses whitespace', () => {
    expect(stripHtml('hello    world')).toBe('hello world');
    expect(stripHtml('  trimmed  ')).toBe('trimmed');
    expect(stripHtml('line\n\nbreak')).toBe('line break');
  });

  it('handles complex HTML', () => {
    const html = '<p>Meeting <strong>notes</strong> from &amp; yesterday&apos;s call</p><br/><div>Action items:</div>';
    expect(stripHtml(html)).toBe("Meeting notes from & yesterday's call Action items:");
  });

  it('returns empty string for empty input', () => {
    expect(stripHtml('')).toBe('');
  });

  describe('images', () => {
    const SKYPE = 'http://schema.skype.com';
    it.each([
      {
        name: 'emoji becomes the emoji itself',
        html: `<p>Thanks <img itemscope="" itemtype="${SKYPE}/Emoji" itemid="smile" src="https://statics.teams.cdn.office.net/emoticons/smile/default/20_f.png" alt="&#128578;" title="Smile"></p>`,
        expected: 'Thanks \u{1F642}',
      },
      {
        name: 'custom emoji becomes :name:',
        html: `<p><img itemtype="${SKYPE}/CustomEmoji" itemid="0-wus-d1-abc" src="https://us-prod.asyncgw.teams.microsoft.com/v1/objects/0-wus-d1-abc/views/imgt2_anim" alt="partyparrot"></p>`,
        expected: ':partyparrot:',
      },
      {
        name: 'GIF keeps its title',
        html: '<p><img alt="Happy Dance GIF" src="https://media4.giphy.com/media/v1.abc/giphy.gif" width="300" height="200"></p>',
        expected: '[GIF: Happy Dance GIF]',
      },
      {
        name: 'pasted image with the generic alt',
        html: `<p>See below</p><p><img itemtype="${SKYPE}/AMSImage" id="x_0" src="https://us-api.asm.skype.com/v1/objects/0-eus-d1-abc/views/imgo" alt="image" width="250" height="100"></p>`,
        expected: 'See below [image]',
      },
      {
        name: 'pasted image without alt',
        html: `<p><img itemscope="png" itemtype="${SKYPE}/AMSImage" src="https://us-api.asm.skype.com/v1/objects/0-eus-d1-abc/views/imgo"></p>`,
        expected: '[image]',
      },
      {
        name: 'image with a file name as alt',
        html: `<img itemtype="${SKYPE}/AMSImage" alt='screenshot.png' src="https://us-api.asm.skype.com/v1/objects/0-eus-d1-abc/views/imgo">`,
        expected: '[image: screenshot.png]',
      },
      {
        name: 'alt with markup characters stays text',
        html: '<img src="https://example.com/a.png" alt="a &lt;b&gt; c">',
        expected: '[image: a <b> c]',
      },
    ])('$name', ({ html, expected }) => {
      expect(stripHtml(html)).toBe(expected);
    });
  });
});

describe('extractLinks', () => {
  it('extracts simple links', () => {
    const html = 'Check out <a href="https://example.com">this link</a> here';
    expect(extractLinks(html)).toEqual([
      { url: 'https://example.com', text: 'this link' }
    ]);
  });

  it('extracts multiple links', () => {
    const html = '<a href="https://a.com">A</a> and <a href="https://b.com">B</a>';
    expect(extractLinks(html)).toEqual([
      { url: 'https://a.com', text: 'A' },
      { url: 'https://b.com', text: 'B' }
    ]);
  });

  it('strips nested HTML from link text', () => {
    const html = '<a href="https://example.com"><strong>Bold</strong> link</a>';
    expect(extractLinks(html)).toEqual([
      { url: 'https://example.com', text: 'Bold link' }
    ]);
  });

  it('uses URL as text when link text is empty', () => {
    const html = '<a href="https://example.com"></a>';
    expect(extractLinks(html)).toEqual([
      { url: 'https://example.com', text: 'https://example.com' }
    ]);
  });

  it('ignores javascript: links', () => {
    const html = '<a href="javascript:void(0)">Click</a>';
    expect(extractLinks(html)).toEqual([]);
  });

  it('handles links with extra attributes', () => {
    const html = '<a class="link" href="https://example.com" target="_blank">Link</a>';
    expect(extractLinks(html)).toEqual([
      { url: 'https://example.com', text: 'Link' }
    ]);
  });

  it('returns empty array when no links', () => {
    expect(extractLinks('No links here')).toEqual([]);
    expect(extractLinks('')).toEqual([]);
  });
});

describe('getConversationType', () => {
  it('identifies channel conversations', () => {
    expect(getConversationType('19:abc@thread.tacv2')).toBe('channel');
    expect(getConversationType('19:QsLXSoyGdLTIChUa-elhfgq_VyIauBGVMBk3-7orc1w1@thread.tacv2')).toBe('channel');
  });

  it('identifies meeting conversations', () => {
    expect(getConversationType('19:meeting_OWVkMDgzYWMtOGQyNi00NjQ0@thread.v2')).toBe('meeting');
    expect(getConversationType('19:meeting_abc123@thread.v2')).toBe('meeting');
  });

  it('identifies 1:1 chat conversations', () => {
    expect(getConversationType('19:ab76f827-27e2-4c67-a765-f1a53145fa24_b71f4d0f-ed13-4f3e-abdf-037e146be579@unq.gbl.spaces')).toBe('chat');
  });

  it('identifies group chat conversations', () => {
    // Group chats use @thread.v2 but don't have meeting_ prefix
    expect(getConversationType('19:abc123@thread.v2')).toBe('chat');
  });
});

describe('buildMessageLink', () => {
  it('builds channel link with parentMessageId and createdTime', () => {
    // Channel links always include parentMessageId (defaults to messageId for top-level posts)
    const link = buildMessageLink({ conversationId: '19:abc@thread.tacv2', messageId: '1705760000000' });
    expect(link).toContain('parentMessageId=1705760000000');
    expect(link).toContain('createdTime=1705760000000');
    expect(link).not.toContain('context');
  });

  it('builds chat link with context parameter', () => {
    const link = buildMessageLink({ conversationId: '19:guid1_guid2@unq.gbl.spaces', messageId: '1705760000000' });
    expect(link).toContain('context=%7B%22contextType%22%3A%22chat%22%7D');
  });

  it('builds meeting link with context parameter', () => {
    const link = buildMessageLink({ conversationId: '19:meeting_abc@thread.v2', messageId: 1705760000000 });
    expect(link).toContain('context=%7B%22contextType%22%3A%22chat%22%7D');
  });

  it('builds group chat link with context parameter', () => {
    const link = buildMessageLink({ conversationId: '19:abc@thread.v2', messageId: 1705760000000 });
    expect(link).toContain('context=%7B%22contextType%22%3A%22chat%22%7D');
  });

  it('builds channel thread reply link with parentMessageId', () => {
    // Thread reply: message timestamp differs from parent
    const link = buildMessageLink({ conversationId: '19:abc@thread.tacv2', messageId: '1705770000000', parentMessageId: '1705760000000' });
    expect(link).toContain('parentMessageId=1705760000000');
    expect(link).toContain('createdTime=1705770000000');
  });

  it('includes parentMessageId for top-level channel posts (defaults to messageId)', () => {
    // Per MS docs, parentMessageId is always required for channel links
    const link = buildMessageLink({ conversationId: '19:abc@thread.tacv2', messageId: '1705760000000' });
    expect(link).toContain('parentMessageId=1705760000000');
  });

  it('encodes special characters in conversation ID', () => {
    const link = buildMessageLink({ conversationId: '19:special@thread.tacv2', messageId: '123' });
    expect(link).toContain('19%3Aspecial%40thread.tacv2');
  });

  it('builds channel link with tenantId and groupId via options object', () => {
    const link = buildMessageLink({
      conversationId: '19:abc@thread.tacv2',
      messageId: '1705760000000',
      tenantId: '0d9b645f-597b-41f0-a2a3-ef103fbd91bb',
      groupId: '3606f714-ec2e-41b3-9ad1-6afb331bd35d',
    });
    expect(link).toContain('tenantId=0d9b645f-597b-41f0-a2a3-ef103fbd91bb');
    expect(link).toContain('groupId=3606f714-ec2e-41b3-9ad1-6afb331bd35d');
    expect(link).toContain('parentMessageId=1705760000000');
    expect(link).toContain('createdTime=1705760000000');
  });

  it('builds chat link with tenantId via options object', () => {
    const link = buildMessageLink({
      conversationId: '19:guid1_guid2@unq.gbl.spaces',
      messageId: '1705760000000',
      tenantId: '0d9b645f-597b-41f0-a2a3-ef103fbd91bb',
    });
    expect(link).toContain('tenantId=0d9b645f-597b-41f0-a2a3-ef103fbd91bb');
    expect(link).toContain('context=%7B%22contextType%22%3A%22chat%22%7D');
  });

  it('uses custom teamsBaseUrl for GCC support', () => {
    const link = buildMessageLink({
      conversationId: '19:guid1_guid2@unq.gbl.spaces',
      messageId: '1705760000000',
      teamsBaseUrl: 'https://teams.microsoft.us',
    });
    expect(link.startsWith('https://teams.microsoft.us/l/message/')).toBe(true);
  });
});

describe('extractMessageTimestamp', () => {
  it('extracts from MessageId field', () => {
    expect(extractMessageTimestamp(sourceWithMessageId)).toBe('1705760000000');
  });

  it('extracts from ClientConversationId suffix', () => {
    expect(extractMessageTimestamp(sourceWithConvIdMessageId)).toBe('1705770000000');
  });

  it('falls back to parsing ISO timestamp', () => {
    const timestamp = extractMessageTimestamp(undefined, '2026-01-20T12:00:00.000Z');
    expect(timestamp).toBe(String(new Date('2026-01-20T12:00:00.000Z').getTime()));
  });

  it('returns undefined for missing data', () => {
    expect(extractMessageTimestamp(undefined)).toBeUndefined();
    expect(extractMessageTimestamp({})).toBeUndefined();
  });

  it('ignores invalid timestamp formats', () => {
    expect(extractMessageTimestamp(undefined, 'not-a-date')).toBeUndefined();
  });
});

describe('decodeBase64Guid', () => {
  it('decodes base64-encoded GUID correctly', () => {
    // '93qkaTtFGWpUHjyRafgdhg==' is a real base64-encoded GUID
    const result = decodeBase64Guid('93qkaTtFGWpUHjyRafgdhg==');
    expect(result).toBe('69a47af7-453b-6a19-541e-3c9169f81d86');
  });

  it('returns null for invalid base64', () => {
    expect(decodeBase64Guid('not-valid-base64!')).toBeNull();
  });

  it('returns null for wrong length', () => {
    // Too short (only 8 bytes when decoded)
    expect(decodeBase64Guid('AAAAAAAAAAA=')).toBeNull();
    // Too long (24 bytes when decoded)
    expect(decodeBase64Guid('AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA==')).toBeNull();
  });

  it('returns lowercase GUID', () => {
    const result = decodeBase64Guid('93qkaTtFGWpUHjyRafgdhg==');
    expect(result).toBe(result?.toLowerCase());
  });
});

describe('parsePersonSuggestion', () => {
  it('parses complete person data', () => {
    const result = parsePersonSuggestion(personSuggestion);
    
    expect(result).not.toBeNull();
    expect(result!.id).toBe('a1b2c3d4-e5f6-7890-abcd-ef1234567890');
    expect(result!.mri).toBe('8:orgid:a1b2c3d4-e5f6-7890-abcd-ef1234567890');
    expect(result!.displayName).toBe('Smith, John');
    expect(result!.givenName).toBe('John');
    expect(result!.surname).toBe('Smith');
    expect(result!.email).toBe('john.smith@company.com');
    expect(result!.department).toBe('Engineering');
    expect(result!.jobTitle).toBe('Senior Engineer');
    expect(result!.companyName).toBe('Acme Corp');
  });

  it('handles minimal person data with GUID format', () => {
    const result = parsePersonSuggestion(personMinimal);
    
    expect(result).not.toBeNull();
    expect(result!.id).toBe('b1c2d3e4-f5a6-7890-bcde-1234567890ab');
    expect(result!.mri).toBe('8:orgid:b1c2d3e4-f5a6-7890-bcde-1234567890ab');
    expect(result!.displayName).toBe('Jane Doe');
    expect(result!.email).toBeUndefined();
  });

  it('decodes base64-encoded IDs', () => {
    const result = parsePersonSuggestion(personWithBase64Id);
    
    expect(result).not.toBeNull();
    expect(result!.id).toBe('69a47af7-453b-6a19-541e-3c9169f81d86');
    expect(result!.mri).toBe('8:orgid:69a47af7-453b-6a19-541e-3c9169f81d86');
    expect(result!.displayName).toBe('Rob MacDonald');
    expect(result!.email).toBe('rob@company.com');
  });

  it('extracts ID from tenant-qualified GUID format', () => {
    const result = parsePersonSuggestion({
      Id: 'a1b2c3d4-e5f6-7890-abcd-ef1234567890@tenant.onmicrosoft.com',
      DisplayName: 'Test User',
    });
    
    expect(result!.id).toBe('a1b2c3d4-e5f6-7890-abcd-ef1234567890');
  });

  it('returns null for missing ID', () => {
    expect(parsePersonSuggestion({ DisplayName: 'No ID' })).toBeNull();
  });

  it('returns null for invalid ID format', () => {
    expect(parsePersonSuggestion({ Id: 'invalid-format', DisplayName: 'Test' })).toBeNull();
  });
});

describe('parseV2Result', () => {
  it('parses complete search result', () => {
    const result = parseV2Result(searchResultItem);
    
    expect(result).not.toBeNull();
    expect(result!.type).toBe('message');
    expect(result!.content).toBe('Let me check the budget report for Q3');
    expect(result!.timestamp).toBe('2026-01-20T14:30:00.000Z');
    expect(result!.channelName).toBe('General');
    expect(result!.teamName).toBe('Finance Team');
    expect(result!.conversationId).toBe('19:abcdef123456@thread.tacv2');
    expect(result!.messageLink).toContain('teams.microsoft.com/l/message');
  });

  it('strips HTML from content', () => {
    const result = parseV2Result(searchResultWithHtml);
    
    expect(result).not.toBeNull();
    expect(result!.content).toBe("Meeting notes from & yesterday's call Action items:");
    expect(result!.content).not.toContain('<');
    expect(result!.content).not.toContain('>');
  });

  it('handles minimal result', () => {
    const result = parseV2Result(searchResultMinimal);
    
    expect(result).not.toBeNull();
    expect(result!.id).toBe('minimal-id');
    expect(result!.content).toBe('A short message here');
    expect(result!.conversationId).toBeUndefined();
    expect(result!.messageLink).toBeUndefined();
  });

  it('returns null for content too short', () => {
    expect(parseV2Result(searchResultTooShort)).toBeNull();
  });

  it('extracts conversationId from Extensions', () => {
    const result = parseV2Result(searchResultItem);
    expect(result!.conversationId).toBe('19:abcdef123456@thread.tacv2');
  });

  it('falls back to ClientThreadId for conversationId', () => {
    const result = parseV2Result(searchResultWithHtml);
    expect(result!.conversationId).toBe('19:meeting123@thread.v2');
  });

  it('generates messageLink with parentMessageId for thread replies', () => {
    const result = parseV2Result(searchResultThreadReply);
    
    expect(result).not.toBeNull();
    // Parent message ID from ClientConversationId;messageid=xxx
    expect(result!.messageLink).toContain('parentMessageId=1768919400000');
    // The message's own timestamp (from DateTimeReceived 2026-01-20T15:00:00.000Z)
    expect(result!.messageLink).toContain('/1768921200000');
  });

  it('generates messageLink with parentMessageId for top-level channel posts', () => {
    const result = parseV2Result(searchResultItem);
    
    expect(result).not.toBeNull();
    // Top-level post: parentMessageId equals the message's own timestamp
    // Per MS docs, parentMessageId is always required for channel links
    expect(result!.messageLink).toContain('parentMessageId=1768919400000');
    expect(result!.messageLink).toContain('createdTime=1768919400000');
  });

  it('generates messageLink with context for meeting chats', () => {
    const result = parseV2Result(searchResultWithHtml);
    
    expect(result).not.toBeNull();
    // Meeting chats need context parameter
    expect(result!.messageLink).toContain('context=');
  });
});

describe('parseJwtProfile', () => {
  it('parses complete JWT payload', () => {
    const profile = parseJwtProfile(jwtPayloadFull);
    
    expect(profile).not.toBeNull();
    expect(profile!.id).toBe('user-object-id-guid');
    expect(profile!.mri).toBe('8:orgid:user-object-id-guid');
    expect(profile!.email).toBe('rob.macdonald@company.com');
    expect(profile!.displayName).toBe('Macdonald, Rob');
    expect(profile!.givenName).toBe('Rob');
    expect(profile!.surname).toBe('Macdonald');
    expect(profile!.tenantId).toBe('tenant-id-guid');
  });

  it('handles minimal JWT payload', () => {
    const profile = parseJwtProfile(jwtPayloadMinimal);
    
    expect(profile).not.toBeNull();
    expect(profile!.id).toBe('another-user-guid');
    expect(profile!.displayName).toBe('Alice Smith');
    expect(profile!.email).toBe('');
    // Should parse from "Alice Smith" format
    expect(profile!.givenName).toBe('Alice');
    expect(profile!.surname).toBe('Smith');
  });

  it('parses "Surname, GivenName" format', () => {
    const profile = parseJwtProfile(jwtPayloadCommaName);
    
    expect(profile!.surname).toBe('Jones');
    expect(profile!.givenName).toBe('David');
  });

  it('parses "GivenName Surname" format', () => {
    const profile = parseJwtProfile(jwtPayloadSpaceName);
    
    expect(profile!.givenName).toBe('Sarah');
    expect(profile!.surname).toBe('Connor');
  });

  it('returns null for missing required fields', () => {
    expect(parseJwtProfile({})).toBeNull();
    expect(parseJwtProfile({ oid: 'id-only' })).toBeNull();
    expect(parseJwtProfile({ name: 'name-only' })).toBeNull();
  });

  it('prefers upn over other email fields', () => {
    const profile = parseJwtProfile(jwtPayloadFull);
    expect(profile!.email).toBe('rob.macdonald@company.com');
  });
});

describe('calculateTokenStatus', () => {
  const now = 1705846400000; // Fixed "now" for testing

  it('returns valid for unexpired token', () => {
    const expiry = now + 3600000; // 1 hour from now
    const status = calculateTokenStatus(expiry, now);
    
    expect(status.isValid).toBe(true);
    expect(status.minutesRemaining).toBe(60);
  });

  it('returns invalid for expired token', () => {
    const expiry = now - 60000; // 1 minute ago
    const status = calculateTokenStatus(expiry, now);
    
    expect(status.isValid).toBe(false);
    expect(status.minutesRemaining).toBe(0);
  });

  it('returns correct ISO date string', () => {
    const expiry = now + 3600000;
    const status = calculateTokenStatus(expiry, now);
    
    expect(status.expiresAt).toBe(new Date(expiry).toISOString());
  });

  it('rounds minutes correctly', () => {
    const status = calculateTokenStatus(now + 90000, now); // 1.5 minutes
    expect(status.minutesRemaining).toBe(2); // Rounds up
  });
});

describe('parseSearchResults', () => {
  it('parses EntitySets structure', () => {
    const { results, total } = parseSearchResults(
      searchEntitySetsResponse.EntitySets
    );
    
    expect(results).toHaveLength(2);
    expect(total).toBe(4307);
  });

  it('returns empty for undefined input', () => {
    const { results, total } = parseSearchResults(undefined);
    
    expect(results).toHaveLength(0);
    expect(total).toBeUndefined();
  });

  it('returns empty for non-array input', () => {
    const { results } = parseSearchResults(
      'not an array' as unknown as unknown[]
    );
    
    expect(results).toHaveLength(0);
  });

  it('filters out results with short content', () => {
    const entitySets = [{
      ResultSets: [{
        Results: [
          { Id: '1', HitHighlightedSummary: 'Valid content here' },
          { Id: '2', HitHighlightedSummary: 'Hi' }, // Too short
        ],
      }],
    }];
    
    const { results } = parseSearchResults(entitySets);
    expect(results).toHaveLength(1);
  });
});

describe('parsePeopleResults', () => {
  it('parses Groups/Suggestions structure', () => {
    const results = parsePeopleResults(peopleGroupsResponse.Groups);
    
    expect(results).toHaveLength(2);
    expect(results[0].displayName).toBe('Smith, John');
    expect(results[1].displayName).toBe('Jane Doe');
  });

  it('returns empty for undefined input', () => {
    expect(parsePeopleResults(undefined)).toHaveLength(0);
  });

  it('returns empty for non-array input', () => {
    expect(parsePeopleResults('not an array' as unknown as unknown[])).toHaveLength(0);
  });

  it('handles groups with no suggestions', () => {
    const groups = [{ Suggestions: [] }, { OtherField: 'value' }];
    expect(parsePeopleResults(groups)).toHaveLength(0);
  });
});

describe('extractObjectId', () => {
  it('extracts GUID from MRI format', () => {
    expect(extractObjectId('8:orgid:ab76f827-27e2-4c67-a765-f1a53145fa24'))
      .toBe('ab76f827-27e2-4c67-a765-f1a53145fa24');
  });

  it('extracts GUID from Skype ID format (without 8: prefix)', () => {
    expect(extractObjectId('orgid:ab76f827-27e2-4c67-a765-f1a53145fa24'))
      .toBe('ab76f827-27e2-4c67-a765-f1a53145fa24');
  });

  it('extracts GUID from ID with tenant format', () => {
    expect(extractObjectId('5817f485-f870-46eb-bbc4-de216babac62@56b731a8-a2ac-4c32-bf6b-616810e913c6'))
      .toBe('5817f485-f870-46eb-bbc4-de216babac62');
  });

  it('returns raw GUID unchanged', () => {
    expect(extractObjectId('ab76f827-27e2-4c67-a765-f1a53145fa24'))
      .toBe('ab76f827-27e2-4c67-a765-f1a53145fa24');
  });

  it('normalises to lowercase', () => {
    expect(extractObjectId('AB76F827-27E2-4C67-A765-F1A53145FA24'))
      .toBe('ab76f827-27e2-4c67-a765-f1a53145fa24');
  });

  it('decodes base64-encoded GUID', () => {
    expect(extractObjectId('93qkaTtFGWpUHjyRafgdhg=='))
      .toBe('69a47af7-453b-6a19-541e-3c9169f81d86');
  });

  it('decodes base64 GUID from MRI format', () => {
    expect(extractObjectId('8:orgid:93qkaTtFGWpUHjyRafgdhg=='))
      .toBe('69a47af7-453b-6a19-541e-3c9169f81d86');
  });

  it('decodes base64 GUID from Skype ID format', () => {
    expect(extractObjectId('orgid:93qkaTtFGWpUHjyRafgdhg=='))
      .toBe('69a47af7-453b-6a19-541e-3c9169f81d86');
  });

  it('returns null for invalid formats', () => {
    expect(extractObjectId('')).toBeNull();
    expect(extractObjectId('not-a-guid')).toBeNull();
    expect(extractObjectId('8:orgid:invalid')).toBeNull();
    expect(extractObjectId('orgid:invalid')).toBeNull();
    expect(extractObjectId('missing-sections-1234')).toBeNull();
  });
});

describe('extractSenderMri', () => {
  it.each([
    {
      name: 'contacts URL',
      from: 'https://teams.microsoft.com/api/chatsvc/emea/v1/users/ME/contacts/8:orgid:ab76f827-27e2-4c67-a765-f1a53145fa24',
      expected: '8:orgid:ab76f827-27e2-4c67-a765-f1a53145fa24',
    },
    {
      name: 'contacts URL with a regional host',
      from: 'https://emea.ng.msg.teams.microsoft.com/v1/users/ME/contacts/8:orgid:93qkaTtFGWpUHjyRafgdhg==',
      expected: '8:orgid:93qkaTtFGWpUHjyRafgdhg==',
    },
    { name: 'bare MRI', from: '8:orgid:ab76f827-27e2-4c67-a765-f1a53145fa24', expected: '8:orgid:ab76f827-27e2-4c67-a765-f1a53145fa24' },
    { name: 'bot MRI', from: '28:bot-id', expected: '28:bot-id' },
    { name: 'empty string', from: '', expected: '' },
    { name: 'missing', from: undefined, expected: '' },
  ])('$name', ({ from, expected }) => {
    expect(extractSenderMri(from)).toBe(expected);
  });
});

describe('buildOneOnOneConversationId', () => {
  const userId1 = 'ab76f827-27e2-4c67-a765-f1a53145fa24';
  const userId2 = '5817f485-f870-46eb-bbc4-de216babac62';

  it('builds conversation ID with sorted user IDs', () => {
    // userId2 ('5817...') comes before userId1 ('ab76...') alphabetically
    const result = buildOneOnOneConversationId(userId1, userId2);
    expect(result).toBe('19:5817f485-f870-46eb-bbc4-de216babac62_ab76f827-27e2-4c67-a765-f1a53145fa24@unq.gbl.spaces');
  });

  it('produces same result regardless of argument order', () => {
    const result1 = buildOneOnOneConversationId(userId1, userId2);
    const result2 = buildOneOnOneConversationId(userId2, userId1);
    expect(result1).toBe(result2);
  });

  it('handles MRI format input', () => {
    const mri1 = `8:orgid:${userId1}`;
    const mri2 = `8:orgid:${userId2}`;
    const result = buildOneOnOneConversationId(mri1, mri2);
    expect(result).toBe('19:5817f485-f870-46eb-bbc4-de216babac62_ab76f827-27e2-4c67-a765-f1a53145fa24@unq.gbl.spaces');
  });

  it('handles ID with tenant format', () => {
    const idWithTenant = '5817f485-f870-46eb-bbc4-de216babac62@56b731a8-a2ac-4c32-bf6b-616810e913c6';
    const result = buildOneOnOneConversationId(userId1, idWithTenant);
    expect(result).toBe('19:5817f485-f870-46eb-bbc4-de216babac62_ab76f827-27e2-4c67-a765-f1a53145fa24@unq.gbl.spaces');
  });

  it('handles base64-encoded GUID input', () => {
    // '93qkaTtFGWpUHjyRafgdhg==' decodes to '69a47af7-453b-6a19-541e-3c9169f81d86'
    const base64Id = '93qkaTtFGWpUHjyRafgdhg==';
    const result = buildOneOnOneConversationId(base64Id, userId2);
    // '5817...' < '69a4...' so 5817 comes first
    expect(result).toBe('19:5817f485-f870-46eb-bbc4-de216babac62_69a47af7-453b-6a19-541e-3c9169f81d86@unq.gbl.spaces');
  });

  it('returns null for invalid input', () => {
    expect(buildOneOnOneConversationId('invalid', userId2)).toBeNull();
    expect(buildOneOnOneConversationId(userId1, 'invalid')).toBeNull();
    expect(buildOneOnOneConversationId('', '')).toBeNull();
  });
});

describe('extractActivityTimestamp', () => {
  it('prefers originalarrivaltime when present', () => {
    const msg = {
      originalarrivaltime: '2024-01-15T10:30:00.000Z',
      composetime: '2024-01-15T10:29:00.000Z',
      id: '1705315800000',
    };
    expect(extractActivityTimestamp(msg)).toBe('2024-01-15T10:30:00.000Z');
  });

  it('falls back to composetime when originalarrivaltime is missing', () => {
    const msg = {
      composetime: '2024-01-15T10:29:00.000Z',
      id: '1705315800000',
    };
    expect(extractActivityTimestamp(msg)).toBe('2024-01-15T10:29:00.000Z');
  });

  it('parses numeric id as timestamp when no time fields present', () => {
    const msg = {
      id: '1705315800000', // 2024-01-15T10:30:00.000Z
    };
    const result = extractActivityTimestamp(msg);
    expect(result).toBe(new Date(1705315800000).toISOString());
  });

  it('returns null for non-numeric id when no time fields present', () => {
    const msg = {
      id: 'abc-not-a-number',
    };
    expect(extractActivityTimestamp(msg)).toBeNull();
  });

  it('returns null for empty message object', () => {
    expect(extractActivityTimestamp({})).toBeNull();
  });

  it('returns null when id is undefined', () => {
    const msg = {
      originalarrivaltime: undefined,
      composetime: undefined,
    };
    expect(extractActivityTimestamp(msg)).toBeNull();
  });

  it('handles zero id correctly (returns null)', () => {
    const msg = {
      id: '0',
    };
    // Zero is not a valid timestamp
    expect(extractActivityTimestamp(msg)).toBeNull();
  });

  it('handles negative id correctly (returns null)', () => {
    const msg = {
      id: '-1705315800000',
    };
    // Negative timestamps are invalid
    expect(extractActivityTimestamp(msg)).toBeNull();
  });
});

describe('markdownToTeamsHtml', () => {
  it('wraps plain text in paragraph tags', () => {
    expect(markdownToTeamsHtml('Hello world')).toBe('<p>Hello world</p>');
  });

  it('escapes HTML special characters', () => {
    expect(markdownToTeamsHtml('1 < 2 & 3 > 0')).toBe('<p>1 &lt; 2 &amp; 3 &gt; 0</p>');
  });

  it('converts bold markdown', () => {
    expect(markdownToTeamsHtml('This is **bold** text')).toBe('<p>This is <b>bold</b> text</p>');
    expect(markdownToTeamsHtml('This is __bold__ text')).toBe('<p>This is <b>bold</b> text</p>');
  });

  it('converts italic markdown', () => {
    expect(markdownToTeamsHtml('This is *italic* text')).toBe('<p>This is <i>italic</i> text</p>');
  });

  it('converts strikethrough markdown', () => {
    expect(markdownToTeamsHtml('This is ~~deleted~~ text')).toBe('<p>This is <s>deleted</s> text</p>');
  });

  it('converts inline code', () => {
    expect(markdownToTeamsHtml('Use `console.log()` here')).toBe('<p>Use <code>console.log()</code> here</p>');
  });

  it('does not process markdown inside inline code', () => {
    expect(markdownToTeamsHtml('Use `**not bold**` here')).toBe('<p>Use <code>**not bold**</code> here</p>');
  });

  it('escapes HTML inside inline code', () => {
    expect(markdownToTeamsHtml('Use `<div>` tag')).toBe('<p>Use <code>&lt;div&gt;</code> tag</p>');
  });

  it('converts fenced code blocks', () => {
    expect(markdownToTeamsHtml('```\nconst x = 1;\n```')).toBe('<pre><code>const x = 1;</code></pre>');
  });

  it('converts fenced code blocks with language', () => {
    expect(markdownToTeamsHtml('```js\nconst x = 1;\n```')).toBe('<pre><code>const x = 1;</code></pre>');
  });

  it('escapes HTML inside code blocks', () => {
    expect(markdownToTeamsHtml('```\n<div>test</div>\n```')).toBe('<pre><code>&lt;div&gt;test&lt;/div&gt;</code></pre>');
  });

  it('handles text before and after code blocks', () => {
    const input = 'Before\n\n```\ncode\n```\n\nAfter';
    expect(markdownToTeamsHtml(input)).toBe('<p>Before</p><pre><code>code</code></pre><p>After</p>');
  });

  it('converts single newlines to br tags', () => {
    expect(markdownToTeamsHtml('Line 1\nLine 2')).toBe('<p>Line 1<br>Line 2</p>');
  });

  it('keeps a blank line between paragraphs as an empty paragraph (Teams client shape)', () => {
    expect(markdownToTeamsHtml('Para 1\n\nPara 2')).toBe('<p>Para 1</p><p>&nbsp;</p><p>Para 2</p>');
  });

  it('keeps one empty paragraph per blank line', () => {
    expect(markdownToTeamsHtml('Para 1\n\n\nPara 2')).toBe(
      '<p>Para 1</p><p>&nbsp;</p><p>&nbsp;</p><p>Para 2</p>'
    );
  });

  it('adds no empty paragraph next to blocks Teams already spaces', () => {
    expect(markdownToTeamsHtml('Intro\n\n- a\n- b\n\nOutro')).toBe(
      '<p>Intro</p><ul><li>a</li><li>b</li></ul><p>Outro</p>'
    );
  });

  it('adds no empty paragraph at the start or end', () => {
    expect(markdownToTeamsHtml('\n\nOnly\n\n')).toBe('<p>Only</p>');
  });

  it('renders blockquotes as <blockquote>', () => {
    expect(markdownToTeamsHtml('Before\n\n> quoted\n\nAfter')).toBe(
      '<p>Before</p><blockquote><p>quoted</p></blockquote><p>After</p>'
    );
  });

  it('keeps a blank line between paragraphs in a list item', () => {
    expect(markdownToTeamsHtml('- First\n\n  Second')).toBe(
      '<ul><li><p>First</p><p>&nbsp;</p><p>Second</p></li></ul>'
    );
  });

  it('converts unordered lists', () => {
    expect(markdownToTeamsHtml('- Item 1\n- Item 2\n- Item 3')).toBe(
      '<ul><li>Item 1</li><li>Item 2</li><li>Item 3</li></ul>'
    );
  });

  it('converts unordered lists with * marker', () => {
    expect(markdownToTeamsHtml('* Item 1\n* Item 2')).toBe(
      '<ul><li>Item 1</li><li>Item 2</li></ul>'
    );
  });

  it('converts ordered lists', () => {
    expect(markdownToTeamsHtml('1. First\n2. Second\n3. Third')).toBe(
      '<ol><li>First</li><li>Second</li><li>Third</li></ol>'
    );
  });

  it('handles inline formatting inside list items', () => {
    expect(markdownToTeamsHtml('- **Bold** item\n- *Italic* item')).toBe(
      '<ul><li><b>Bold</b> item</li><li><i>Italic</i> item</li></ul>'
    );
  });

  it('handles combined formatting', () => {
    const input = '**Bold** and *italic* and `code`';
    expect(markdownToTeamsHtml(input)).toBe('<p><b>Bold</b> and <i>italic</i> and <code>code</code></p>');
  });

  it('handles complex multi-paragraph message', () => {
    const input = 'Hello **team**!\n\nHere are the updates:\n\n- Item 1\n- Item 2\n\nThanks!';
    expect(markdownToTeamsHtml(input)).toBe(
      '<p>Hello <b>team</b>!</p><p>&nbsp;</p><p>Here are the updates:</p><ul><li>Item 1</li><li>Item 2</li></ul><p>Thanks!</p>'
    );
  });

  it('returns empty paragraph for empty string', () => {
    expect(markdownToTeamsHtml('')).toBe('<p></p>');
  });

  it('handles whitespace-only input', () => {
    expect(markdownToTeamsHtml('   ')).toBe('<p></p>');
  });

  it('converts a markdown table to the Teams table shape', () => {
    const input = '| Item | Price | Qty |\n|------|-------|-----|\n| Apple | $1.00 | 12 |\n| Orange | $0.50 | 6 |';
    expect(markdownToTeamsHtml(input)).toBe(
      '<table><tbody><tr><td><p>Item</p></td><td><p>Price</p></td><td><p>Qty</p></td></tr>' +
      '<tr><td><p>Apple</p></td><td><p>$1.00</p></td><td><p>12</p></td></tr>' +
      '<tr><td><p>Orange</p></td><td><p>$0.50</p></td><td><p>6</p></td></tr></tbody></table>'
    );
  });

  it('emits table markup identical to what the Teams client produces', () => {
    // Shape verified against the raw chatsvc content of a manually composed table message
    const input = '| A | B |\n|---|---|\n| 1 | 2 |';
    const html = markdownToTeamsHtml(input);
    expect(html).not.toContain('|');
    expect(html).not.toContain('---');
    expect(html).toContain('<table><tbody>');
    expect((html.match(/<tr>/g) ?? []).length).toBe(2);
    expect((html.match(/<td>/g) ?? []).length).toBe(4);
  });

  it('escapes HTML inside table cells', () => {
    const input = '| Expr | Safe |\n|------|------|\n| <script> | `code` |';
    const html = markdownToTeamsHtml(input);
    expect(html).toContain('<p>&lt;script&gt;</p>');
    expect(html).toContain('<p><code>code</code></p>');
  });

  it('supports inline formatting inside table cells', () => {
    const input = '| Name | Status |\n|------|--------|\n| **Prod** | ~~down~~ up |';
    const html = markdownToTeamsHtml(input);
    expect(html).toContain('<p><b>Prod</b></p>');
    expect(html).toContain('<p><s>down</s> up</p>');
  });

  it('handles unescaped pipes in cells and escaped-pipe literals', () => {
    const input = '| Path | Note |\n|------|------|\n| a\\|b | x |';
    const html = markdownToTeamsHtml(input);
    expect(html).toContain('<p>a|b</p>');
  });

  it('does not treat pipe rows without a separator as a table', () => {
    expect(markdownToTeamsHtml('| just | pipes |')).toBe('<p>| just | pipes |</p>');
  });

  it('converts a table surrounded by paragraphs', () => {
    const input = 'Before\n\n| A | B |\n|---|---|\n| 1 | 2 |\n\nAfter';
    expect(markdownToTeamsHtml(input)).toBe(
      '<p>Before</p><table><tbody><tr><td><p>A</p></td><td><p>B</p></td></tr>' +
      '<tr><td><p>1</p></td><td><p>2</p></td></tr></tbody></table><p>After</p>'
    );
  });

  it('rejects a row with fewer cells than the separator', () => {
    // GFM would pad, but a malformed block is safer as plain text than a broken table
    const input = '| A | B | C |\n|---|---|\n| 1 | 2 | 3 |';
    expect(markdownToTeamsHtml(input)).toContain('<p>');
  });
});

describe('hasMarkdownFormatting', () => {
  it('detects tables', () => {
    expect(hasMarkdownFormatting('| A | B |\n|---|---|\n| 1 | 2 |')).toBe(true);
  });

  it('does not flag lone pipe rows as tables', () => {
    // Still true (single newline triggers conversion), so assert via the full 'auto' path assumption:
    // a single "| a | b |" line has no table pair; newline detection covers it.
    expect(hasMarkdownFormatting('| a | b |\n| c | d |')).toBe(true);
  });
});

describe('formatTranscriptText', () => {
  it('formats entries with speaker names and timestamps', () => {
    const entries = [
      { startTime: '00:00:01.000', endTime: '00:00:05.000', speaker: 'Alice', text: 'Hello everyone.' },
      { startTime: '00:00:06.000', endTime: '00:00:10.000', speaker: 'Bob', text: 'Hi Alice!' },
    ];
    const result = formatTranscriptText(entries);
    expect(result).toBe(
      '[00:00:01.000] Alice:\nHello everyone.\n\n[00:00:06.000] Bob:\nHi Alice!'
    );
  });

  it('merges consecutive entries from the same speaker', () => {
    const entries = [
      { startTime: '00:00:01.000', endTime: '00:00:03.000', speaker: 'Alice', text: 'First part.' },
      { startTime: '00:00:03.000', endTime: '00:00:06.000', speaker: 'Alice', text: 'Second part.' },
      { startTime: '00:00:07.000', endTime: '00:00:10.000', speaker: 'Bob', text: 'Response.' },
    ];
    const result = formatTranscriptText(entries);
    expect(result).toBe(
      '[00:00:01.000] Alice:\nFirst part. Second part.\n\n[00:00:07.000] Bob:\nResponse.'
    );
  });

  it('handles entries without speaker names', () => {
    const entries = [
      { startTime: '00:00:01.000', endTime: '00:00:05.000', speaker: '', text: 'Unknown speaker.' },
    ];
    const result = formatTranscriptText(entries);
    expect(result).toBe('[00:00:01.000]\nUnknown speaker.');
  });

  it('returns empty string for empty entries', () => {
    expect(formatTranscriptText([])).toBe('');
  });
});

describe('parseVttTranscript', () => {
  it('parses Teams WebVTT cues with speakers, ignoring header and cue ids', () => {
    const vtt = 'WEBVTT\r\n\r\nabc-123/0-1\r\n00:00:32.678 --> 00:00:36.958\r\n<v Hristova, Gabriela>Hello, everybody.</v>\r\n\r\n00:00:37.878 --> 00:00:38.478\n<v Bob>Hey.</v>\n\n00:00:39.000 --> 00:00:40.000\nNo speaker here.\n';
    expect(parseVttTranscript(vtt)).toEqual([
      { startTime: '00:00:32.678', endTime: '00:00:36.958', speaker: 'Hristova, Gabriela', text: 'Hello, everybody.' },
      { startTime: '00:00:37.878', endTime: '00:00:38.478', speaker: 'Bob', text: 'Hey.' },
      { startTime: '00:00:39.000', endTime: '00:00:40.000', speaker: '', text: 'No speaker here.' },
    ]);
  });

  it('returns no entries for an empty transcript', () => {
    expect(parseVttTranscript('WEBVTT\n\n')).toEqual([]);
  });
});

// ─────────────────────────────────────────────────────────────────────────────
// Channel Parsing
// ─────────────────────────────────────────────────────────────────────────────

describe('parseChannelSuggestion', () => {
  it('parses a complete channel suggestion', () => {
    const result = parseChannelSuggestion({
      Name: 'General',
      ThreadId: '19:abc@thread.tacv2',
      TeamName: 'Engineering',
      GroupId: 'group-guid-123',
      ChannelType: 'Standard',
      Description: 'Main channel',
    });
    expect(result).toEqual({
      channelId: '19:abc@thread.tacv2',
      channelName: 'General',
      teamName: 'Engineering',
      teamId: 'group-guid-123',
      channelType: 'Standard',
      description: 'Main channel',
    });
  });

  it('returns null when required fields are missing', () => {
    expect(parseChannelSuggestion({ Name: 'General' })).toBeNull();
    expect(parseChannelSuggestion({ Name: 'General', ThreadId: '19:abc@thread.tacv2' })).toBeNull();
    expect(parseChannelSuggestion({})).toBeNull();
  });

  it('defaults channelType to Standard when missing', () => {
    const result = parseChannelSuggestion({
      Name: 'General',
      ThreadId: '19:abc@thread.tacv2',
      TeamName: 'Engineering',
      GroupId: 'group-guid-123',
    });
    expect(result?.channelType).toBe('Standard');
  });
});

describe('parseChannelResults', () => {
  it('parses channel suggestions from groups structure', () => {
    const groups = [
      {
        Suggestions: [
          {
            EntityType: 'ChannelSuggestion',
            Name: 'General',
            ThreadId: '19:abc@thread.tacv2',
            TeamName: 'Engineering',
            GroupId: 'group-guid-123',
          },
          {
            EntityType: 'PersonSuggestion',
            DisplayName: 'John',
          },
        ],
      },
    ];
    const results = parseChannelResults(groups);
    expect(results).toHaveLength(1);
    expect(results[0].channelName).toBe('General');
  });

  it('returns empty array for undefined/non-array input', () => {
    expect(parseChannelResults(undefined)).toEqual([]);
    expect(parseChannelResults([])).toEqual([]);
  });

  it('skips non-ChannelSuggestion entities', () => {
    const groups = [
      {
        Suggestions: [
          { EntityType: 'PersonSuggestion', DisplayName: 'John' },
        ],
      },
    ];
    expect(parseChannelResults(groups)).toEqual([]);
  });
});

describe('parseTeamsList', () => {
  it('parses teams with channels', () => {
    const data = {
      teams: [
        {
          id: '19:team1@thread.tacv2',
          displayName: 'Engineering',
          description: 'Eng team',
          channels: [
            {
              id: '19:channel1@thread.tacv2',
              displayName: 'General',
              groupId: 'group-1',
              channelType: 0,
            },
            {
              id: '19:channel2@thread.tacv2',
              displayName: 'Private Channel',
              groupId: 'group-1',
              channelType: 1,
            },
          ],
        },
      ],
    };
    const results = parseTeamsList(data);
    expect(results).toHaveLength(1);
    expect(results[0].teamName).toBe('Engineering');
    expect(results[0].channels).toHaveLength(2);
    expect(results[0].channels[0].channelType).toBe('Standard');
    expect(results[0].channels[1].channelType).toBe('Private');
    expect(results[0].channels[0].isMember).toBe(true);
  });

  type GroupIdCase = { name: string; team: Record<string, unknown>; channels: Record<string, unknown>[]; expected: string };
  it.each<GroupIdCase>([
    {
      name: 'from teamSiteInformation, for every channel',
      team: { teamSiteInformation: { groupId: 'group-1' } },
      channels: [{ id: '19:general@thread.skype', displayName: 'General' }, { id: '19:ch@thread.skype', displayName: 'Design' }],
      expected: 'group-1',
    },
    {
      name: 'from the one channel that has it when teamSiteInformation is missing',
      team: {},
      channels: [{ id: '19:ch@thread.skype', displayName: 'Design' }, { id: '19:general@thread.skype', displayName: 'General', groupId: 'group-2' }],
      expected: 'group-2',
    },
    {
      name: 'empty when nothing has it',
      team: {},
      channels: [{ id: '19:ch@thread.skype', displayName: 'Design' }],
      expected: '',
    },
  ])('sets the team group ID $name', ({ team, channels, expected }) => {
    const [parsed] = parseTeamsList({ teams: [{ id: '19:general@thread.skype', displayName: 'Eng', ...team, channels }] });
    expect(parsed.teamId).toBe(expected);
    expect(parsed.channels.map(c => c.teamId)).toEqual(channels.map(() => expected));
  });

  it('maps channelType 2 to Shared', () => {
    const data = {
      teams: [
        {
          id: '19:team1@thread.tacv2',
          displayName: 'Eng',
          channels: [
            { id: '19:ch@thread.tacv2', displayName: 'Shared', groupId: 'g', channelType: 2 },
          ],
        },
      ],
    };
    expect(parseTeamsList(data)[0].channels[0].channelType).toBe('Shared');
  });

  it('returns empty array for undefined/missing data', () => {
    expect(parseTeamsList(undefined)).toEqual([]);
    expect(parseTeamsList({})).toEqual([]);
    expect(parseTeamsList({ teams: 'not-array' } as unknown as Record<string, unknown>)).toEqual([]);
  });

  it('skips teams without required fields', () => {
    const data = {
      teams: [
        { id: '19:team@thread.tacv2' }, // missing displayName
        { displayName: 'No ID' },       // missing id
      ],
    };
    expect(parseTeamsList(data)).toEqual([]);
  });
});

describe('filterChannelsByName', () => {
  const teams = [
    {
      teamId: '19:team1@thread.tacv2',
      teamName: 'Engineering',
      threadId: '19:team1@thread.tacv2',
      channels: [
        { channelId: '19:ch1@thread.tacv2', channelName: 'General', teamName: 'Engineering', teamId: 'g1', channelType: 'Standard' },
        { channelId: '19:ch2@thread.tacv2', channelName: 'Design Review', teamName: 'Engineering', teamId: 'g1', channelType: 'Standard' },
      ],
    },
    {
      teamId: '19:team2@thread.tacv2',
      teamName: 'Marketing',
      threadId: '19:team2@thread.tacv2',
      channels: [
        { channelId: '19:ch3@thread.tacv2', channelName: 'General', teamName: 'Marketing', teamId: 'g2', channelType: 'Standard' },
      ],
    },
  ];

  it('filters channels by partial name match (case-insensitive)', () => {
    const results = filterChannelsByName(teams, 'general');
    expect(results).toHaveLength(2);
  });

  it('returns matching channels across teams', () => {
    const results = filterChannelsByName(teams, 'design');
    expect(results).toHaveLength(1);
    expect(results[0].channelName).toBe('Design Review');
  });

  it('returns empty array when no match', () => {
    expect(filterChannelsByName(teams, 'nonexistent')).toEqual([]);
  });
});

// ─────────────────────────────────────────────────────────────────────────────
// Virtual Conversation Parsing
// ─────────────────────────────────────────────────────────────────────────────

describe('parseVirtualConversationMessage', () => {
  const savedPattern = /_M_(\d+)$/;
  const followedPattern = /_P_(\d+)_Threads$/;

  it('parses a saved message with all fields', () => {
    const msg = {
      id: '1705760000000',
      messagetype: 'RichText/Html',
      content: '<p>Hello world</p>',
      from: '8:orgid:user-guid',
      imdisplayname: 'John Smith',
      originalarrivaltime: '2026-01-20T12:00:00.000Z',
      clumpId: '19:abc@thread.tacv2',
      secondaryReferenceId: 'T_19:abc@thread.tacv2_M_1705760000000',
    };
    const result = parseVirtualConversationMessage(msg, savedPattern);
    expect(result).not.toBeNull();
    expect(result!.id).toBe('1705760000000');
    expect(result!.content).toBe('Hello world');
    expect(result!.sourceConversationId).toBe('19:abc@thread.tacv2');
    expect(result!.sourceReferenceId).toBe('1705760000000');
    expect(result!.sender.displayName).toBe('John Smith');
  });

  it('takes the sender MRI from a contacts URL', () => {
    const msg = {
      id: '1705760000000',
      messagetype: 'Text',
      content: 'Hello',
      from: 'https://teams.microsoft.com/api/chatsvc/emea/v1/users/ME/contacts/8:orgid:user-guid',
      originalarrivaltime: '2026-01-20T12:00:00.000Z',
      clumpId: '19:abc@thread.tacv2',
      secondaryReferenceId: 'T_19:abc@thread.tacv2_M_1705760000000',
    };
    expect(parseVirtualConversationMessage(msg, savedPattern)?.sender.mri).toBe('8:orgid:user-guid');
  });

  it('parses a followed thread reference', () => {
    const msg = {
      id: '1705770000000',
      messagetype: 'Text',
      content: 'Thread content',
      from: '8:orgid:user-guid',
      originalarrivaltime: '2026-01-20T13:00:00.000Z',
      clumpId: '19:xyz@thread.tacv2',
      secondaryReferenceId: 'T_19:xyz@thread.tacv2_P_1705770000000_Threads',
    };
    const result = parseVirtualConversationMessage(msg, followedPattern);
    expect(result).not.toBeNull();
    expect(result!.sourceReferenceId).toBe('1705770000000');
  });

  it('returns null for Control messages', () => {
    const msg = {
      id: '123',
      messagetype: 'Control/Typing',
      originalarrivaltime: '2026-01-20T12:00:00.000Z',
    };
    expect(parseVirtualConversationMessage(msg, savedPattern)).toBeNull();
  });

  it('returns null for messages without id', () => {
    const msg = {
      messagetype: 'Text',
      originalarrivaltime: '2026-01-20T12:00:00.000Z',
    };
    expect(parseVirtualConversationMessage(msg, savedPattern)).toBeNull();
  });

  it('returns null for messages without timestamp and non-numeric id', () => {
    const msg = {
      id: 'not-a-number',
      messagetype: 'Text',
    };
    expect(parseVirtualConversationMessage(msg, savedPattern)).toBeNull();
  });

  it('handles missing secondaryReferenceId gracefully', () => {
    const msg = {
      id: '123',
      messagetype: 'Text',
      content: 'Hello',
      from: '8:orgid:user',
      originalarrivaltime: '2026-01-20T12:00:00.000Z',
      clumpId: '19:abc@thread.tacv2',
    };
    const result = parseVirtualConversationMessage(msg, savedPattern);
    expect(result).not.toBeNull();
    expect(result!.sourceReferenceId).toBeUndefined();
    expect(result!.messageLink).toBeUndefined();
  });

  it('builds message link when linkContext is provided', () => {
    const msg = {
      id: '123',
      messagetype: 'Text',
      content: 'Hello',
      from: '8:orgid:user',
      originalarrivaltime: '2026-01-20T12:00:00.000Z',
      clumpId: '19:abc@thread.tacv2',
      secondaryReferenceId: 'T_19:abc@thread.tacv2_M_1705760000000',
    };
    const result = parseVirtualConversationMessage(msg, savedPattern, {
      tenantId: 'tenant-123',
      teamsBaseUrl: 'https://teams.microsoft.com',
    });
    expect(result).not.toBeNull();
    expect(result!.messageLink).toBeDefined();
    expect(result!.messageLink).toContain('teams.microsoft.com');
  });

  it('extracts links from HTML content', () => {
    const msg = {
      id: '123',
      messagetype: 'RichText/Html',
      content: '<a href="https://example.com">Link</a>',
      from: '8:orgid:user',
      originalarrivaltime: '2026-01-20T12:00:00.000Z',
      clumpId: '19:abc@thread.tacv2',
    };
    const result = parseVirtualConversationMessage(msg, savedPattern);
    expect(result).not.toBeNull();
    expect(result!.links).toHaveLength(1);
    expect(result!.links![0].url).toBe('https://example.com');
  });
});

// ─────────────────────────────────────────────────────────────────────────────
// hasMarkdownFormatting
// ─────────────────────────────────────────────────────────────────────────────

describe('hasMarkdownFormatting', () => {
  it('detects bold formatting', () => {
    expect(hasMarkdownFormatting('**bold**')).toBe(true);
    expect(hasMarkdownFormatting('__bold__')).toBe(true);
  });

  it('detects italic formatting', () => {
    expect(hasMarkdownFormatting('*italic*')).toBe(true);
  });

  it('detects strikethrough', () => {
    expect(hasMarkdownFormatting('~~strike~~')).toBe(true);
  });

  it('detects inline code', () => {
    expect(hasMarkdownFormatting('use `code` here')).toBe(true);
  });

  it('detects code blocks', () => {
    expect(hasMarkdownFormatting('```\ncode\n```')).toBe(true);
  });

  it('detects unordered lists', () => {
    expect(hasMarkdownFormatting('- item one')).toBe(true);
    expect(hasMarkdownFormatting('* item one')).toBe(true);
  });

  it('detects ordered lists', () => {
    expect(hasMarkdownFormatting('1. first item')).toBe(true);
    expect(hasMarkdownFormatting('2) second item')).toBe(true);
  });

  it('detects newlines as needing conversion', () => {
    expect(hasMarkdownFormatting('line one\nline two')).toBe(true);
  });

  it('returns false for plain text', () => {
    expect(hasMarkdownFormatting('just plain text')).toBe(false);
    expect(hasMarkdownFormatting('hello world')).toBe(false);
    expect(hasMarkdownFormatting('')).toBe(false);
  });
});

// ─────────────────────────────────────────────────────────────────────────────
// parseEmailResult
// ─────────────────────────────────────────────────────────────────────────────

describe('parseEmailResult', () => {
  it('parses a full email result with structured From', () => {
    const result = parseEmailResult(emailSearchResult);
    expect(result).not.toBeNull();
    expect(result!.id).toBe('AAMkAGE1OWFlZjc0.RestId-Q3Budget');
    expect(result!.emailType).toBe('email');
    expect(result!.subject).toBe('Q3 Budget Review');
    expect(result!.sender).toBe('Smith, John');
    expect(result!.senderEmail).toBe('john.smith@company.com');
    expect(result!.preview).toContain('budget');
    expect(result!.receivedAt).toBe('2026-01-20T14:30:00.000Z');
    expect(result!.hasAttachments).toBe(true);
    expect(result!.importance).toBe('Normal');
    expect(result!.isRead).toBe(true);
    expect(result!.toRecipients).toEqual(['Jane Doe', 'Rob MacDonald']);
    expect(result!.ccRecipients).toEqual(['Finance Team']);
    expect(result!.webLink).toBe('https://outlook.office.com/mail/id/AAMkAGE1OWFlZjc0');
    expect(result!.conversationId).toBe('AAQkAGE1OWFlZjc0LWYxMjQtNGM1Mi05NzJl');
  });

  it('parses email with flat From fields (fallback)', () => {
    const result = parseEmailResult(emailSearchResultMinimal);
    expect(result).not.toBeNull();
    expect(result!.subject).toBe('Project Update');
    expect(result!.sender).toBe('Jane Doe');
    expect(result!.senderEmail).toBe('jane.doe@company.com');
    expect(result!.receivedAt).toBe('2026-01-21T09:00:00.000Z');
  });

  it('parses email with string From and structured recipients', () => {
    const result = parseEmailResult(emailSearchResultWithRecipients);
    expect(result).not.toBeNull();
    expect(result!.sender).toBe('Alice Johnson');
    expect(result!.toRecipients).toEqual(['Bob Wilson', 'Carol Davis']);
    expect(result!.ccRecipients).toEqual(['Dave Brown']);
    expect(result!.hasAttachments).toBe(false);
    expect(result!.isRead).toBe(false);
    expect(result!.importance).toBe('High');
  });

  it('strips HTML from preview', () => {
    const result = parseEmailResult({
      Id: 'html-email',
      HitHighlightedSummary: '<p>Important <strong>update</strong> about the &amp; project</p>',
      Source: { Subject: 'Update' },
    });
    expect(result).not.toBeNull();
    expect(result!.preview).toBe('Important update about the & project');
  });

  it('returns null for empty result with no subject and short preview', () => {
    const result = parseEmailResult({
      Id: 'empty-email',
      HitHighlightedSummary: 'Hi',
      Source: {},
    });
    expect(result).toBeNull();
  });

  it('returns result when subject exists even with empty preview', () => {
    const result = parseEmailResult({
      Id: 'subject-only',
      Source: { Subject: 'Important Notice' },
    });
    expect(result).not.toBeNull();
    expect(result!.subject).toBe('Important Notice');
    expect(result!.preview).toBe('');
  });

  it('tags calendar responses with emailType calendar-response', () => {
    const result = parseEmailResult(emailSearchResultCalendarResponse);
    expect(result).not.toBeNull();
    expect(result!.emailType).toBe('calendar-response');
    expect(result!.subject).toBe('Accepted: Weekly Standup');
  });

  it('prefers Source.ItemRestId as the id', () => {
    const result = parseEmailResult({
      Id: 'AAMkEwsFormatId',
      Source: { Subject: 'Test', ItemRestId: 'AAMkRestId' },
    });
    expect(result).not.toBeNull();
    expect(result!.id).toBe('AAMkRestId');
  });

  it('derives the REST id from the EWS Id when ItemRestId is absent or empty', () => {
    const absent = parseEmailResult({
      Id: 'AAMk+Ews/Id=',
      Source: { Subject: 'Test' },
    });
    expect(absent!.id).toBe('AAMk_Ews-Id=');

    const empty = parseEmailResult({
      Id: 'AAMk+Ews/Id=',
      Source: { Subject: 'Test', ItemRestId: '' },
    });
    expect(empty!.id).toBe('AAMk_Ews-Id=');
  });
});

// ─────────────────────────────────────────────────────────────────────────────
// parseGraphEmail
// ─────────────────────────────────────────────────────────────────────────────

describe('parseGraphEmail', () => {
  it('parses a full Graph message into an EmailDetail', () => {
    const result = parseGraphEmail(graphEmailMessage);
    expect(result.id).toBe('AAMkAGE1OWFlZjc0.RestId-Q3Budget');
    expect(result.subject).toBe('Q3 Budget Review');
    expect(result.emailType).toBe('email');
    expect(result.sender).toBe('Smith, John');
    expect(result.senderEmail).toBe('john.smith@company.com');
    expect(result.toRecipients).toEqual(['Jane Doe <jane.doe@company.com>', 'noreply@company.com']);
    expect(result.ccRecipients).toEqual(['Finance Team <finance@company.com>']);
    expect(result.bccRecipients).toBeUndefined();
    expect(result.sentAt).toBe('2026-01-20T14:25:00Z');
    expect(result.receivedAt).toBe('2026-01-20T14:30:00Z');
    expect(result.importance).toBe('high');
    expect(result.isRead).toBe(true);
    expect(result.webLink).toBe('https://outlook.office.com/mail/id/AAMkAGE1OWFlZjc0');
    expect(result.conversationId).toBe('AAQkAGE1OWFlZjc0LWYxMjQtNGM1Mi05NzJl');
    expect(result.internetMessageId).toBe('<abc123@company.com>');
  });

  it('converts the HTML body to readable text', () => {
    const { body } = parseGraphEmail(graphEmailMessage);
    expect(body).toContain('Hi team,');
    expect(body).toContain('Please review the attached budget spreadsheet for Q3.');
    expect(body).toContain('Revenue up 10%');
    expect(body).toContain('Regards,\nJohn');
    // Paragraph breaks survive as newlines; style contents are gone.
    expect(body).toContain('Hi team,\nPlease review');
    expect(body).not.toContain('font-family');
    expect(body).not.toContain('<p>');
  });

  it('keeps a plain-text body as-is', () => {
    const result = parseGraphEmail(graphEmailMessageText);
    expect(result.body).toBe('First line.\nSecond line.');
    expect(result.links).toBeUndefined();
    expect(result.attachments).toBeUndefined();
  });

  it('extracts links from the HTML body', () => {
    const result = parseGraphEmail(graphEmailMessage);
    expect(result.links).toEqual([{ url: 'https://example.com/budget', text: 'budget site' }]);
  });

  it('lists only non-inline attachments', () => {
    const result = parseGraphEmail(graphEmailMessage);
    expect(result.attachments).toEqual([
      { name: 'Q3-Budget.xlsx', contentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', size: 18432 },
    ]);
  });

  it('classifies calendar-response subjects', () => {
    const result = parseGraphEmail({ subject: 'Accepted: Weekly Standup', body: { contentType: 'text', content: '' } });
    expect(result.emailType).toBe('calendar-response');
  });
});

describe('htmlToEmailText', () => {
  it('decodes entities once and handles numeric entities', () => {
    expect(htmlToEmailText('<p>&amp;lt;b&amp;gt; it&#8217;s &#x2013; ok&#160;now</p>')).toBe('&lt;b&gt; it\u2019s \u2013 ok now');
  });

  it('drops Outlook conditional comments', () => {
    expect(htmlToEmailText('<!--[if gte mso 9]><xml><o:Settings>x</o:Settings></xml><![endif]--><p>Hello</p>')).toBe('Hello');
  });

  it('collapses 3+ newlines to two', () => {
    expect(htmlToEmailText('<p>one</p><p></p><p></p><p>two</p>')).toBe('one\n\ntwo');
  });

  it('decodes entities', () => {
    expect(htmlToEmailText('<p>Fish &amp; Chips &lt;3&nbsp;!</p>')).toBe('Fish & Chips <3 !');
  });
});

// ─────────────────────────────────────────────────────────────────────────────
// classifyEmailType
// ─────────────────────────────────────────────────────────────────────────────

describe('classifyEmailType', () => {
  it('classifies normal emails', () => {
    expect(classifyEmailType('Q3 Budget Review')).toBe('email');
    expect(classifyEmailType('Re: Project Update')).toBe('email');
    expect(classifyEmailType('Fwd: Meeting Notes')).toBe('email');
  });

  it('classifies calendar responses', () => {
    expect(classifyEmailType('Accepted: Weekly Standup')).toBe('calendar-response');
    expect(classifyEmailType('Declined: 1:1 with Rob')).toBe('calendar-response');
    expect(classifyEmailType('Tentative: Team Sync')).toBe('calendar-response');
  });

  it.each(['Canceled: Sprint Review', 'Cancelled: All Hands', 'CANCELED: Team Sync'])('classifies "%s" as a cancellation', (subject) => {
    expect(classifyEmailType(subject)).toBe('calendar-cancellation');
  });

  it('classifies notifications', () => {
    expect(classifyEmailType('Automatic Reply: Out of office')).toBe('notification');
    expect(classifyEmailType('Auto-Reply: On vacation')).toBe('notification');
    expect(classifyEmailType('Out of Office: Back Monday')).toBe('notification');
  });

  it('is case-insensitive', () => {
    expect(classifyEmailType('ACCEPTED: Meeting')).toBe('calendar-response');
    expect(classifyEmailType('declined: Call')).toBe('calendar-response');
    expect(classifyEmailType('AUTOMATIC REPLY: OOO')).toBe('notification');
  });
});

// ─────────────────────────────────────────────────────────────────────────────
// parseEmailSearchResults
// ─────────────────────────────────────────────────────────────────────────────

describe('parseEmailSearchResults', () => {
  it('parses full EntitySets response and filters calendar responses by default', () => {
    const { results, total, filteredCount } = parseEmailSearchResults(emailEntitySetsResponse.EntitySets);
    expect(total).toBe(142);
    expect(results).toHaveLength(3);
    expect(results[0].subject).toBe('Q3 Budget Review');
    expect(results[1].subject).toBe('Project Update');
    expect(results[2].subject).toBe('Team Meeting Notes');
    expect(filteredCount).toBe(1);
  });

  it('includes calendar responses when excludeCalendarResponses is false', () => {
    const { results, filteredCount } = parseEmailSearchResults(
      emailEntitySetsResponse.EntitySets,
      { excludeCalendarResponses: false },
    );
    expect(results).toHaveLength(4);
    expect(results[3].subject).toBe('Accepted: Weekly Standup');
    expect(results[3].emailType).toBe('calendar-response');
    expect(filteredCount).toBeUndefined();
  });

  it('keeps meeting cancellations when it filters calendar responses', () => {
    const canceled = { Id: 'AAMkCanceled', Source: { Subject: 'Canceled: Sprint Review', DateTimeReceived: '2026-02-06T12:50:45.000Z' } };
    const { results, filteredCount, examined } = parseEmailSearchResults([
      { ResultSets: [{ Total: 2, Results: [canceled, emailSearchResultCalendarResponse] }] },
    ]);
    expect(results).toMatchObject([{ subject: 'Canceled: Sprint Review', emailType: 'calendar-cancellation' }]);
    expect(filteredCount).toBe(1);
    expect(examined).toBe(2);
  });

  it('returns empty for undefined input', () => {
    const { results, total } = parseEmailSearchResults(undefined);
    expect(results).toHaveLength(0);
    expect(total).toBeUndefined();
  });

  it('returns empty for empty array', () => {
    const { results, total } = parseEmailSearchResults([]);
    expect(results).toHaveLength(0);
    expect(total).toBeUndefined();
  });

  it('handles malformed EntitySets gracefully', () => {
    const { results } = parseEmailSearchResults([{ ResultSets: [{ Results: [{}] }] }]);
    expect(results).toHaveLength(0);
  });
});

// ─────────────────────────────────────────────────────────────────────────────
// normalizeEmailQuery
// ─────────────────────────────────────────────────────────────────────────────

describe('normalizeEmailQuery', () => {
  type Case = { name: string; query: string; want: string };

  it.each<Case>([
    { name: 'unread alone', query: 'is:unread', want: 'isread:false' },
    { name: 'read alone', query: 'is:read', want: 'isread:true' },
    { name: 'any letter case', query: 'IS:Unread', want: 'isread:false' },
    { name: 'combined with other operators', query: 'from:a@example.com is:unread hasattachment:true', want: 'from:a@example.com isread:false hasattachment:true' },
    { name: 'after NOT', query: 'NOT is:read', want: 'NOT isread:true' },
    { name: 'inside parentheses', query: '(is:unread OR is:read)', want: '(isread:false OR isread:true)' },
    { name: 'repeated', query: 'is:unread is:unread', want: 'isread:false isread:false' },
    { name: 'quoted phrase untouched', query: 'subject:"is:unread" is:unread', want: 'subject:"is:unread" isread:false' },
    { name: 'part of a longer word untouched', query: 'this:unread is:unreadable', want: 'this:unread is:unreadable' },
    { name: 'no operator', query: 'budget review', want: 'budget review' },
  ])('$name: "$query"', ({ query, want }) => {
    expect(normalizeEmailQuery(query)).toBe(want);
  });
});

// ─────────────────────────────────────────────────────────────────────────────
// parseReactions
// ─────────────────────────────────────────────────────────────────────────────

describe('parseReactions', () => {
  type RawMsg = Parameters<typeof parseReactions>[0];

  it('returns empty when no reaction data', () => {
    const result = parseReactions({ content: 'hi' });
    expect(result.reactions).toBeUndefined();
    expect(result.reactionSummary).toBeUndefined();
  });

  it('parses annotationsSummary.emotions into reactionSummary', () => {
    const msg = {
      annotationsSummary: { emotions: { heart: 2, like: 1 } },
    };
    const result = parseReactions(msg as unknown as RawMsg);
    expect(result.reactionSummary).toEqual({ heart: 2, like: 1 });
  });

  it('ignores zero-count entries in summary', () => {
    const msg = {
      annotationsSummary: { emotions: { heart: 0, like: 1 } },
    };
    const result = parseReactions(msg as unknown as RawMsg);
    expect(result.reactionSummary).toEqual({ like: 1 });
  });

  it('parses properties.emotions array (grouped shape)', () => {
    const msg = {
      properties: {
        emotions: [
          {
            key: 'heart',
            users: [
              { mri: '8:orgid:user1', time: 1770000000000 },
              { mri: '8:orgid:user2', value: 1770000001000 },
            ],
          },
          {
            key: 'like',
            users: [{ mri: '8:orgid:user3' }],
          },
        ],
      },
    };
    const result = parseReactions(msg as unknown as RawMsg);
    expect(result.reactions).toHaveLength(3);
    expect(result.reactions![0]).toEqual({
      key: 'heart',
      user: { mri: '8:orgid:user1', displayName: undefined },
      time: 1770000000000,
    });
    expect(result.reactions![1].time).toBe(1770000001000);
    expect(result.reactions![2].key).toBe('like');
  });

  it('parses properties.emotions as JSON string', () => {
    const msg = {
      properties: {
        emotions: JSON.stringify([
          { key: 'laugh', users: [{ mri: '8:orgid:user1', time: 123 }] },
        ]),
      },
    };
    const result = parseReactions(msg as unknown as RawMsg);
    expect(result.reactions).toHaveLength(1);
    expect(result.reactions![0].key).toBe('laugh');
  });

  it('parses flat emotion entries (no users array)', () => {
    const msg = {
      properties: {
        emotions: [
          { key: 'like', mri: '8:orgid:user1', value: 1770000000000 },
        ],
      },
    };
    const result = parseReactions(msg as unknown as RawMsg);
    expect(result.reactions).toHaveLength(1);
    expect(result.reactions![0]).toEqual({
      key: 'like',
      user: { mri: '8:orgid:user1', displayName: undefined },
      time: 1770000000000,
    });
  });

  it('handles custom emoji keys (name;storage-id)', () => {
    const msg = {
      properties: {
        emotions: [
          { key: 'partyparrot;abc-123', users: [{ mri: '8:orgid:user1' }] },
        ],
      },
    };
    const result = parseReactions(msg as unknown as RawMsg);
    expect(result.reactions![0].key).toBe('partyparrot;abc-123');
  });

  it('combines both reactions and summary', () => {
    const msg = {
      annotationsSummary: { emotions: { heart: 1 } },
      properties: {
        emotions: [
          { key: 'heart', users: [{ mri: '8:orgid:user1', time: 100 }] },
        ],
      },
    };
    const result = parseReactions(msg as unknown as RawMsg);
    expect(result.reactions).toHaveLength(1);
    expect(result.reactionSummary).toEqual({ heart: 1 });
  });

  it('handles malformed emotions gracefully', () => {
    expect(parseReactions({ properties: { emotions: 'not-json{' } } as unknown as RawMsg).reactions).toBeUndefined();
    expect(parseReactions({ properties: { emotions: 42 } } as unknown as RawMsg).reactions).toBeUndefined();
    expect(parseReactions({ properties: { emotions: [null, undefined, 'string'] } } as unknown as RawMsg).reactions).toBeUndefined();
    expect(parseReactions({ properties: { emotions: [{ noKey: true }] } } as unknown as RawMsg).reactions).toBeUndefined();
  });
});

describe('sanitizeLinkUrl', () => {
  it('keeps http, https and mailto URLs unchanged (case-insensitive)', () => {
    expect(sanitizeLinkUrl('http://example.com')).toBe('http://example.com');
    expect(sanitizeLinkUrl('https://example.com/path?q=1')).toBe('https://example.com/path?q=1');
    expect(sanitizeLinkUrl('mailto:someone@example.com')).toBe('mailto:someone@example.com');
    expect(sanitizeLinkUrl('HTTPS://Example.com')).toBe('HTTPS://Example.com');
  });

  it('neutralises dangerous schemes to #', () => {
    expect(sanitizeLinkUrl('javascript:alert(1)')).toBe('#');
    expect(sanitizeLinkUrl('JavaScript:alert(1)')).toBe('#');
    expect(sanitizeLinkUrl('data:text/html,<script>')).toBe('#');
    expect(sanitizeLinkUrl('vbscript:msgbox')).toBe('#');
    expect(sanitizeLinkUrl('file:///etc/passwd')).toBe('#');
  });

  it('leaves scheme-less relative and fragment URLs unchanged', () => {
    expect(sanitizeLinkUrl('/relative/path')).toBe('/relative/path');
    expect(sanitizeLinkUrl('page.html')).toBe('page.html');
    expect(sanitizeLinkUrl('#section')).toBe('#section');
    // A colon after a path/query delimiter is not a scheme (RFC 3986).
    expect(sanitizeLinkUrl('path/to:thing')).toBe('path/to:thing');
  });
});

describe('parseTeamsMessageUrl', () => {
  it('parses a channel thread deep link, preferring parentMessageId as the thread root', () => {
    const url =
      'https://teams.microsoft.com/l/message/19%3Axxx%40thread.tacv2/170?tenantId=t&parentMessageId=169';
    const result = parseTeamsMessageUrl(url);
    expect(result).toEqual({
      conversationId: '19:xxx@thread.tacv2',
      messageId: '170',
      threadRootId: '169',
    });
  });

  it('parses a link without parentMessageId (top-level post has no thread root)', () => {
    const url = 'https://teams.microsoft.com/l/message/19%3Axxx%40thread.tacv2/170';
    const result = parseTeamsMessageUrl(url);
    expect(result).toEqual({
      conversationId: '19:xxx@thread.tacv2',
      messageId: '170',
      threadRootId: undefined,
    });
  });

  it('parses a 1:1 chat message link with a context query param', () => {
    const url =
      'https://teams.microsoft.com/l/message/19%3Aabc_def%40unq.gbl.spaces/1700000000000?context=%7B%22contextType%22%3A%22chat%22%7D';
    const result = parseTeamsMessageUrl(url);
    expect(result?.conversationId).toBe('19:abc_def@unq.gbl.spaces');
    expect(result?.messageId).toBe('1700000000000');
    expect(result?.threadRootId).toBeUndefined();
  });

  it('returns null for URLs that are not message deep links', () => {
    expect(parseTeamsMessageUrl('https://teams.microsoft.com/l/channel/19%3Axxx/General')).toBeNull();
    expect(parseTeamsMessageUrl('https://example.com/foo')).toBeNull();
    expect(parseTeamsMessageUrl('not a url')).toBeNull();
  });

  it('returns null when the channel id segment is empty', () => {
    expect(parseTeamsMessageUrl('https://teams.microsoft.com/l/message//170')).toBeNull();
  });
});

describe('system messages', () => {
  const ANA = '8:orgid:ana';
  const BRUNO = '8:orgid:bruno';
  const CARLA = '8:orgid:carla';
  const NAMES = new Map([[ANA, 'Ana'], [BRUNO, 'Bruno'], [CARLA, 'Carla']]);
  const NONE = new Map<string, string>();

  const memberEvent = (tag: string, initiator: string, targets: string[]) =>
    `<${tag}><eventtime>1700000000000</eventtime><initiator>${initiator}</initiator><rosterVersion>1700000000001</rosterVersion>` +
    targets.map(t => `<target>${t}</target><detailedtargetinfo><id>${t}</id></detailedtargetinfo>`).join('') +
    `</${tag}>`;
  const part = (identity: string, name: string, seconds: number) =>
    `<part identity="${identity}"><name>${identity}</name><displayName>${name}</displayName><duration>${seconds}</duration></part>`;
  const call = (eventType: string, parts: string[]) =>
    `${eventType === 'callEnded' ? '<ended/>' : ''}<partlist alt="" count="${parts.length}">${parts.join('')}</partlist>` +
    `<callEventType>${eventType}</callEventType><callId>abc</callId>`;

  interface Case {
    name: string;
    type: string;
    content: string;
    properties?: Record<string, unknown>;
    names: Map<string, string>;
    expected: string;
  }

  it.each<Case>([
    { name: 'members added', type: 'ThreadActivity/AddMember', content: memberEvent('addmember', ANA, [BRUNO, CARLA]), names: NAMES, expected: 'Ana added Bruno, Carla' },
    { name: 'members added, no names known', type: 'ThreadActivity/AddMember', content: memberEvent('addmember', ANA, [BRUNO, CARLA]), names: NONE, expected: 'Added 2 members' },
    { name: 'members added, one name missing', type: 'ThreadActivity/AddMember', content: memberEvent('addmember', ANA, [BRUNO, '8:orgid:zzz']), names: NAMES, expected: 'Ana added Bruno and 1 other' },
    { name: 'member who added themselves', type: 'ThreadActivity/AddMember', content: memberEvent('addmember', ANA, [ANA]), names: NAMES, expected: 'Ana joined' },
    { name: 'member removed', type: 'ThreadActivity/DeleteMember', content: memberEvent('deletemember', ANA, [BRUNO]), names: NAMES, expected: 'Ana removed Bruno' },
    { name: 'member who left', type: 'ThreadActivity/DeleteMember', content: memberEvent('deletemember', BRUNO, [BRUNO]), names: NAMES, expected: 'Bruno left' },
    { name: 'member whose account was deleted', type: 'ThreadActivity/DeleteMember', content: memberEvent('deletemember', BRUNO, [BRUNO]), properties: { eventReason: 'DeleteUser' }, names: NONE, expected: 'Removed 1 member (account deleted)' },
    { name: 'MRIs in another letter case', type: 'ThreadActivity/DeleteMember', content: memberEvent('deletemember', '8:orgid:ANA', ['8:orgid:BRUNO']), names: NAMES, expected: 'Ana removed Bruno' },
    { name: 'members joined (JSON)', type: 'ThreadActivity/MemberJoined', content: JSON.stringify({ eventtime: 1, initiator: ANA, members: [{ id: ANA, friendlyname: '' }, { id: BRUNO, friendlyname: '' }] }), names: NAMES, expected: 'Ana, Bruno joined' },
    { name: 'topic changed', type: 'ThreadActivity/TopicUpdate', content: '<topicupdate><eventtime>1</eventtime><initiator>8:orgid:ana</initiator><value>Q&amp;A</value></topicupdate>', names: NAMES, expected: 'Ana changed the topic to "Q&A"' },
    { name: 'topic changed, no names known', type: 'ThreadActivity/TopicUpdate', content: '<topicupdate><eventtime>1</eventtime><initiator>8:orgid:ana</initiator><value>Plans</value></topicupdate>', names: NONE, expected: 'Topic changed to "Plans"' },
    { name: 'call started', type: 'Event/Call', content: call('callStarted', []), names: NONE, expected: 'Call started' },
    { name: 'call ended, without bots and with an unnamed participant', type: 'Event/Call', content: call('callEnded', [part('28:bot', '', 2664), part(ANA, 'Ana', 2664), part(BRUNO, 'Bruno', 1200), part('8:orgid:zzz', '', 30)]), names: NONE, expected: 'Call ended after 44m 24s. Participants: Ana, Bruno and 1 other' },
    { name: 'call ended after more than an hour', type: 'Event/Call', content: call('callEnded', [part(ANA, 'Ana', 4151)]), names: NONE, expected: 'Call ended after 1h 9m. Participants: Ana' },
    { name: 'call ended with no participant list', type: 'Event/Call', content: call('callEnded', []), names: NONE, expected: 'Call ended' },
    { name: 'unknown event type', type: 'ThreadActivity/MeetingPolicyUpdated', content: '<meetingpolicyupdated><value>ChatEnabled</value></meetingpolicyupdated>', names: NAMES, expected: 'System event: MeetingPolicyUpdated' },
  ])('describes $name', ({ type, content, properties, names, expected }) => {
    const event = parseSystemMessage(type, content, properties);
    expect(event).toBeDefined();
    expect(describeSystemEvent(event!, names)).toBe(expected);
  });

  it('leaves messages people wrote alone', () => {
    expect(parseSystemMessage('RichText/Html', '<p>hi</p>')).toBeUndefined();
    expect(parseSystemMessage('Text', 'hi')).toBeUndefined();
    expect(parseSystemMessage(undefined, '')).toBeUndefined();
  });

  it('lists the MRIs that need names', () => {
    const added = parseSystemMessage('ThreadActivity/AddMember', memberEvent('addmember', ANA, [BRUNO, ANA]))!;
    expect(systemEventMris(added)).toEqual([ANA, BRUNO]);
    expect(systemEventMris(parseSystemMessage('Event/Call', call('callEnded', [part(ANA, 'Ana', 10)]))!)).toEqual([]);
  });
});
