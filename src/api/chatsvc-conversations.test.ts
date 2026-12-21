/**
 * Unit tests for conversation-list parsing.
 */

import { describe, it, expect, vi, beforeEach } from 'vitest';
import { httpRequest } from '../utils/http.js';
import { requireMessageAuthWithConfig } from '../utils/auth-guards.js';
import { resolveNames } from './profile-api.js';
import { ok, err } from '../types/result.js';
import { ErrorCode, createError } from '../types/errors.js';
import { parseConversation, formatMemberNames, getConversations, classifyChatType, type ChatType } from './chatsvc-conversations.js';
import { getMyTeamsAndChannels } from './csa-api.js';

vi.mock('../utils/http.js', () => ({ httpRequest: vi.fn() }));
vi.mock('../utils/auth-guards.js', () => ({ requireMessageAuthWithConfig: vi.fn() }));
vi.mock('./profile-api.js', () => ({ resolveNames: vi.fn() }));
vi.mock('./csa-api.js', () => ({ getMyTeamsAndChannels: vi.fn() }));

const mockHttp = vi.mocked(httpRequest);
const mockResolveNames = vi.mocked(resolveNames);
const SELF = '8:orgid:aaa';

describe('parseConversation', () => {
  it('parses a 1:1 chat with a last-message preview', () => {
    const result = parseConversation({
      id: '19:aaa_bbb@unq.gbl.spaces',
      lastMessage: {
        imdisplayname: 'Bob',
        content: '<p>Hi there</p>',
        originalarrivaltime: '2026-06-30T10:00:00Z',
      },
    });
    expect(result).toEqual({
      conversationId: '19:aaa_bbb@unq.gbl.spaces',
      topic: '',
      chatType: 'oneOnOne',
      lastMessageTime: '2026-06-30T10:00:00Z',
      lastMessageFrom: 'Bob',
      lastMessagePreview: 'Hi there',
    });
  });

  it('classifies channel, group and meeting conversation IDs', () => {
    expect(parseConversation({ id: '19:x@thread.tacv2', threadProperties: { topic: 'General' } })?.chatType).toBe('channel');
    expect(parseConversation({ id: '19:x@thread.v2' })?.chatType).toBe('group');
    expect(parseConversation({ id: '19:meeting_x@thread.v2' })?.chatType).toBe('meeting');
  });

  it('uses the channel/group topic when present', () => {
    const result = parseConversation({ id: '19:x@thread.tacv2', threadProperties: { topic: 'General' } });
    expect(result?.topic).toBe('General');
  });

  it('truncates a long preview to 120 characters with an ellipsis', () => {
    const long = 'a'.repeat(200);
    const result = parseConversation({ id: '19:x@thread.v2', lastMessage: { content: long } });
    expect(result?.lastMessagePreview.length).toBe(121); // 120 chars + ellipsis
    expect(result?.lastMessagePreview.endsWith('…')).toBe(true);
  });

  it('describes a system event instead of showing its raw content', () => {
    const result = parseConversation({
      id: '19:x@thread.v2',
      lastMessage: {
        messagetype: 'ThreadActivity/AddMember',
        content: '<addmember><eventtime>1700000000000</eventtime><initiator>8:orgid:aaa</initiator><target>8:orgid:bbb</target><target>8:orgid:ccc</target></addmember>',
      },
    });
    expect(result?.lastMessagePreview).toBe('Added 2 members');
  });

  it('returns null when the conversation has no id', () => {
    expect(parseConversation({})).toBeNull();
    expect(parseConversation({ id: '' })).toBeNull();
  });

  it('falls back to composetime when originalarrivaltime is absent', () => {
    const result = parseConversation({
      id: '19:x@thread.v2',
      lastMessage: { composetime: '2026-06-30T09:00:00Z', content: 'hey' },
    });
    expect(result?.lastMessageTime).toBe('2026-06-30T09:00:00Z');
  });
});

describe('formatMemberNames', () => {
  type Case = { name: string; names: string[]; memberCount?: number; want: string };

  it.each<Case>([
    { name: 'one person', names: ['Ana'], want: 'Ana' },
    { name: 'three people', names: ['Ana', 'Bruno', 'Carla'], want: 'Ana, Bruno, Carla' },
    { name: 'more than three', names: ['Ana', 'Bruno', 'Carla', 'Davi'], want: 'Ana, Bruno, Carla + 1 more' },
    { name: 'members without a name are counted', names: ['Ana', 'Carla'], memberCount: 5, want: 'Ana, Carla + 3 more' },
  ])('$name', ({ names, memberCount, want }) => {
    expect(formatMemberNames(names, memberCount)).toBe(want);
  });
});

describe('getConversations display names', () => {
  const listWithNames = () => getConversations({ includeDisplayNames: true });
  const httpOk = (data: unknown) => ok({ status: 200, headers: new Headers(), data });
  function respond(conversations: unknown[], rosters: Record<string, string[]>) {
    mockHttp.mockImplementation(async (url: string) => {
      if (url.includes('/users/ME/conversations')) {
        return ok({ status: 200, headers: new Headers(), data: { conversations } });
      }
      const roster = Object.entries(rosters).find(([id]) => url.includes(encodeURIComponent(id)));
      if (!roster) return err(createError(ErrorCode.NOT_FOUND, 'HTTP 404'));
      return ok({ status: 200, headers: new Headers(), data: { members: roster[1].map(id => ({ id })) } });
    });
  }

  beforeEach(() => {
    vi.clearAllMocks();
    vi.mocked(requireMessageAuthWithConfig).mockReturnValue(ok({
      auth: { skypeToken: 'skype', authToken: 'auth', userMri: SELF },
      region: 'emea',
      baseUrl: 'https://teams.microsoft.com',
    }));
    mockResolveNames.mockImplementation(async mris => new Map(mris
      .filter(mri => !mri.endsWith('zzz'))
      .map(mri => [mri.toLowerCase(), `Name ${mri.slice(-3).toLowerCase()}`])));
  });

  it('names 1:1 chats and group chats without a topic from their members, leaving bots out', async () => {
    respond([
      { id: '19:aaa_bbb@unq.gbl.spaces' },
      { id: '19:untitled@thread.v2' },
      { id: '19:titled@thread.v2', threadProperties: { topic: 'Release' } },
      { id: '19:meeting_x@thread.v2' },
    ], { '19:untitled@thread.v2': [SELF, '28:bot', '8:orgid:CCC', '8:orgid:ddd', '8:orgid:eee', '8:orgid:fff'] });

    const result = await listWithNames();

    expect(result.ok && result.value.conversations.map(c => c.displayName)).toEqual([
      'Name bbb',
      'Name ccc, Name ddd, Name eee + 1 more',
      undefined,
      undefined,
    ]);
    const rosterUrls = mockHttp.mock.calls.map(([url]) => url).filter(url => url.includes('/threads/'));
    expect(rosterUrls).toHaveLength(1);
    expect(mockResolveNames).toHaveBeenCalledTimes(1);
    expect(mockResolveNames.mock.calls[0][0]).toEqual(['8:orgid:bbb', '8:orgid:CCC', '8:orgid:ddd', '8:orgid:eee']);
  });

  it('keeps later chats when one roster is malformed', async () => {
    mockHttp.mockResolvedValueOnce(httpOk({ conversations: [
      { id: '19:bad@thread.v2' }, { id: '19:aaa_bbb@unq.gbl.spaces' },
    ] })).mockResolvedValueOnce(httpOk({ members: [null] }));
    const result = await listWithNames();
    expect(result.ok && result.value.conversations.map(c => c.displayName)).toEqual([undefined, 'Name bbb']);
  });

  it('keeps at most five rosters in flight and preserves list order', async () => {
    const conversations = Array.from({ length: 6 }, (_, i) => ({ id: `19:group${i}@thread.v2` }));
    const release: (() => void)[] = [];
    mockHttp.mockResolvedValueOnce(httpOk({ conversations })).mockImplementation(async url => {
      await new Promise<void>(resolve => release.push(resolve));
      const i = conversations.findIndex(c => url.includes(encodeURIComponent(c.id)));
      return httpOk({ members: [{ id: `8:orgid:id${i}` }] });
    });
    const result = listWithNames();
    await vi.waitFor(() => expect(release).toHaveLength(5));
    release[4]();
    await vi.waitFor(() => expect(release).toHaveLength(6));
    release.forEach(done => done());
    const chats = await result;
    expect(chats.ok && chats.value.conversations.map(c => c.displayName)).toEqual(conversations.map((_, i) => `Name id${i}`));
    expect(mockResolveNames).toHaveBeenCalledTimes(1);
  });

  it('counts members it cannot name', async () => {
    respond([{ id: '19:untitled@thread.v2' }],
      { '19:untitled@thread.v2': [SELF, '8:orgid:ccc', '8:orgid:zzz', '8:orgid:eee', '8:orgid:fff'] });

    const result = await listWithNames();

    expect(result.ok && result.value.conversations[0].displayName).toBe('Name ccc, Name eee + 2 more');
  });

  it('leaves displayName unset when the roster cannot be read', async () => {
    respond([{ id: '19:untitled@thread.v2' }], {});

    const result = await listWithNames();

    expect(result.ok && result.value.conversations[0]).not.toHaveProperty('displayName');
  });
});

describe('classifyChatType', () => {
  type Case = { name: string; id: string; threadProperties?: Record<string, unknown>; want: ChatType };

  it.each<Case>([
    { name: 'an old channel', id: '19:abc@thread.skype', threadProperties: { threadType: 'topic', productThreadType: 'TeamsStandardChannel' }, want: 'channel' },
    { name: 'an old team General channel', id: '19:team@thread.skype', threadProperties: { threadType: 'space', productThreadType: 'TeamsTeam' }, want: 'channel' },
    { name: 'an old group chat', id: '19:grp@thread.skype', threadProperties: { threadType: 'chat', productThreadType: 'Chat' }, want: 'group' },
    { name: 'a group chat', id: '19:grp@thread.v2', threadProperties: { threadType: 'chat', productThreadType: 'Chat' }, want: 'group' },
    { name: 'a 1:1 chat', id: '19:aaa_bbb@unq.gbl.spaces', threadProperties: { threadType: 'chat', productThreadType: 'OneToOneChat' }, want: 'oneOnOne' },
    { name: 'a meeting chat', id: '19:meeting_x@thread.v2', threadProperties: { threadType: 'meeting', productThreadType: 'Meeting' }, want: 'meeting' },
    { name: 'a channel ID without thread properties', id: '19:abc@thread.tacv2', want: 'channel' },
    { name: 'an old ID without thread properties', id: '19:abc@thread.skype', want: 'chat' },
    { name: 'the notes stream', id: '48:notes', threadProperties: { threadType: 'streamofnotes', productThreadType: 'StreamOfNotes' }, want: 'chat' },
  ])('classifies $name as $want', ({ id, threadProperties, want }) => {
    expect(classifyChatType(id, threadProperties)).toBe(want);
  });
});

describe('getConversations channel names', () => {
  const mockTeams = vi.mocked(getMyTeamsAndChannels);
  const GENERAL = '19:team@thread.skype';
  const CHANNEL = '19:design@thread.skype';
  const channel = (channelId: string, channelName: string) =>
    ({ channelId, channelName, teamName: 'Product', teamId: 'group-guid', channelType: 'Standard', isMember: true });

  beforeEach(() => {
    vi.clearAllMocks();
    vi.mocked(requireMessageAuthWithConfig).mockReturnValue(ok({
      auth: { skypeToken: 'skype', authToken: 'auth', userMri: SELF },
      region: 'emea',
      baseUrl: 'https://teams.microsoft.com',
    }));
    mockResolveNames.mockResolvedValue(new Map());
    mockHttp.mockResolvedValue(ok({ status: 200, headers: new Headers(), data: { conversations: [
      { id: GENERAL, threadProperties: { threadType: 'space', productThreadType: 'TeamsTeam', spaceThreadTopic: 'Product' } },
      { id: CHANNEL, threadProperties: { threadType: 'topic', productThreadType: 'TeamsStandardChannel', topic: 'Design' } },
    ] } }));
  });

  it('adds the team name, and names the General channel', async () => {
    mockTeams.mockResolvedValue(ok({ teams: [{ teamId: GENERAL, teamName: 'Product', threadId: GENERAL, channels: [channel(GENERAL, 'General'), channel(CHANNEL, 'Design')] }] }));

    const result = await getConversations({ includeDisplayNames: true });

    expect(result.ok && result.value.conversations.map(({ chatType, topic, displayName, teamName }) => ({ chatType, topic, displayName, teamName }))).toEqual([
      { chatType: 'channel', topic: '', displayName: 'General', teamName: 'Product' },
      { chatType: 'channel', topic: 'Design', displayName: undefined, teamName: 'Product' },
    ]);
    expect(mockTeams).toHaveBeenCalledTimes(1);
  });

  it('leaves the names unset when the teams list cannot be read', async () => {
    mockTeams.mockResolvedValue(err(createError(ErrorCode.API_ERROR, 'HTTP 500')));

    const result = await getConversations({ includeDisplayNames: true });

    expect(result.ok && result.value.conversations.map(c => [c.chatType, c.displayName, c.teamName])).toEqual([
      ['channel', undefined, undefined],
      ['channel', undefined, undefined],
    ]);
  });

  it('does not read the teams list when there is no channel', async () => {
    mockHttp.mockResolvedValue(ok({ status: 200, headers: new Headers(), data: { conversations: [
      { id: '19:meeting_x@thread.v2', threadProperties: { threadType: 'meeting', topic: 'Sync' } },
    ] } }));

    await getConversations({ includeDisplayNames: true });

    expect(mockTeams).not.toHaveBeenCalled();
  });
});
