import { describe, it, expect } from 'vitest';
import { normalizeTeamsQuery } from './parsers-search.js';

const type = (values: string) => `(Extension_SkypeSpaces_ConversationPost_Extension_ThreadType_String:(${values}))`;

describe('normalizeTeamsQuery', () => {
  it.each<{ name: string; query: string; want: string }>([
    { name: 'channels', query: 'is:Channels', want: type('topic OR space') },
    { name: 'chats', query: 'is:Chats', want: type('chat') },
    { name: 'meetings', query: 'is:Meetings', want: type('meeting') },
    { name: 'all messages', query: 'is:Messages', want: type('topic OR space OR chat OR meeting') },
    { name: 'singular, any letter case', query: 'IS:meeting', want: type('meeting') },
    { name: 'between other terms', query: 'budget is:Chats sent:>=2026-01-15', want: `budget ${type('chat')} sent:>=2026-01-15` },
    { name: 'after NOT', query: 'budget NOT is:Chats', want: `budget NOT ${type('chat')}` },
    { name: 'in parentheses', query: '(is:Chats OR is:Meetings) budget', want: `(${type('chat')} OR ${type('meeting')}) budget` },
    { name: 'text in quotes stays', query: '"is:Chats" budget', want: '"is:Chats" budget' },
    { name: 'a longer word stays', query: 'this:Chats is:Chatsworth', want: 'this:Chats is:Chatsworth' },
    { name: 'a query without it stays', query: 'from:ana@contoso.com budget', want: 'from:ana@contoso.com budget' },
  ])('$name', ({ query, want }) => {
    expect(normalizeTeamsQuery(query)).toBe(want);
  });
});
