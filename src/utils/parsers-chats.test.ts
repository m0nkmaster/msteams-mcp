import { describe, it, expect } from 'vitest';
import { parseChatSuggestion, parseChatResults } from './parsers-chats.js';

const suggestion = (overrides: Record<string, unknown> = {}) => ({
  EntityType: 'ChatSuggestion',
  ThreadId: '19:abc@thread.v2',
  Name: 'Release Planning',
  ThreadType: 'Chat',
  LastMessageTime: '2026-10-21T14:12:58.0000000',
  TotalChatMembersCount: 7,
  ChatMembers: [{ DisplayName: 'Ana Silva' }, { DisplayName: 'Bruno Costa' }],
  ...overrides,
});

describe('parseChatSuggestion', () => {
  it('parses a chat with its members', () => {
    expect(parseChatSuggestion(suggestion(), 'release planning')).toEqual({
      conversationId: '19:abc@thread.v2',
      topic: 'Release Planning',
      exactMatch: true,
      threadType: 'Chat',
      lastMessageTime: '2026-10-21T14:12:58.0000000',
      totalMembers: 7,
      members: ['Ana Silva', 'Bruno Costa'],
    });
  });

  it('compares the name with the query ignoring case and extra spaces', () => {
    expect(parseChatSuggestion(suggestion(), '  RELEASE   planning ')?.exactMatch).toBe(true);
  });

  it('does not report a partial match as exact', () => {
    expect(parseChatSuggestion(suggestion(), 'Release')?.exactMatch).toBe(false);
  });

  it('keeps a chat without a name, and never reports it as an exact match', () => {
    const result = parseChatSuggestion(suggestion({ Name: undefined }), '');
    expect(result).toMatchObject({ topic: '', exactMatch: false });
  });

  it('copes with missing optional fields', () => {
    const result = parseChatSuggestion({ ThreadId: '19:abc@thread.v2', ChatMembers: [null, { DisplayName: 42 }] }, 'x');
    expect(result).toEqual({
      conversationId: '19:abc@thread.v2',
      topic: '',
      exactMatch: false,
      threadType: null,
      lastMessageTime: null,
      totalMembers: null,
      members: [],
    });
  });

  it('returns null without a conversation ID', () => {
    expect(parseChatSuggestion(suggestion({ ThreadId: undefined }), 'x')).toBeNull();
  });
});

describe('parseChatResults', () => {
  it('keeps only ChatSuggestion entries, across groups', () => {
    const groups = [
      { Suggestions: [suggestion(), { EntityType: 'ChannelSuggestion', ThreadId: '19:chan@thread.tacv2', Name: 'General' }] },
      { Suggestions: [suggestion({ ThreadId: '19:def@thread.v2', Name: 'Other' })] },
    ];

    expect(parseChatResults(groups, 'Release Planning').map(r => r.conversationId)).toEqual(['19:abc@thread.v2', '19:def@thread.v2']);
  });

  it('returns an empty list for a missing or malformed response', () => {
    expect(parseChatResults(undefined, 'x')).toEqual([]);
    expect(parseChatResults([null, { Suggestions: 'no' }, { Suggestions: [null] }], 'x')).toEqual([]);
  });
});
