import { beforeEach, describe, expect, it, vi } from 'vitest';
import { invokeTool } from './registry.js';
import { httpRequest } from '../utils/http.js';
import { requireSubstrateTokenAsync } from '../utils/auth-guards.js';
import { SUBSTRATE_API } from '../utils/api-config.js';
import { ok, err } from '../types/result.js';
import { ErrorCode, createError } from '../types/errors.js';

vi.mock('../utils/http.js', () => ({ httpRequest: vi.fn() }));
vi.mock('../utils/auth-guards.js', async (importOriginal) => ({
  ...(await importOriginal<typeof import('../utils/auth-guards.js')>()),
  requireSubstrateTokenAsync: vi.fn(),
}));

const mockHttp = vi.mocked(httpRequest);

const chat = (id: string, name: string) => ({
  EntityType: 'ChatSuggestion',
  ThreadId: id,
  Name: name,
  ThreadType: 'Chat',
  LastMessageTime: '2026-10-21T14:12:58.0000000',
  TotalChatMembersCount: 3,
  ChatMembers: [{ DisplayName: 'Ana Silva' }],
});
const suggestions = (...items: unknown[]) =>
  ok({ status: 200, headers: new Headers(), data: { Groups: [{ Suggestions: items }] } });

beforeEach(() => {
  vi.clearAllMocks();
  vi.mocked(requireSubstrateTokenAsync).mockResolvedValue(ok('substrate-token'));
});

describe('teams_find_chat', () => {
  it('asks the suggestions API for chats and flags the exact match', async () => {
    mockHttp.mockResolvedValueOnce(suggestions(chat('19:one@thread.v2', 'Release Planning'), chat('19:two@thread.v2', 'Release Planning Review')));

    const result = await invokeTool('teams_find_chat', { query: 'release planning' });

    const [url, init] = mockHttp.mock.calls[0] as [string, { method: string; body: string }];
    const body = JSON.parse(init.body);
    expect(url).toBe(SUBSTRATE_API.chatSearch);
    expect(init.method).toBe('POST');
    expect(body.EntityRequests[0]).toMatchObject({ EntityType: 'Chat', Size: 10, Query: { QueryString: 'release planning' } });
    expect(body.cvid).toBeTruthy();
    expect(body.logicalId).toBeTruthy();
    expect(result.success && result.data).toMatchObject({
      query: 'release planning',
      count: 2,
      exactMatches: 1,
      chats: [
        { conversationId: '19:one@thread.v2', topic: 'Release Planning', exactMatch: true },
        { conversationId: '19:two@thread.v2', topic: 'Release Planning Review', exactMatch: false },
      ],
    });
  });

  it('ignores suggestions that are not chats, and honours the limit', async () => {
    mockHttp.mockResolvedValueOnce(suggestions(
      { EntityType: 'ChannelSuggestion', ThreadId: '19:chan@thread.tacv2', Name: 'General' },
      chat('19:one@thread.v2', 'A'),
      chat('19:two@thread.v2', 'B'),
    ));

    const result = await invokeTool('teams_find_chat', { query: 'x', limit: 1 });

    expect(JSON.parse((mockHttp.mock.calls[0][1] as { body: string }).body).EntityRequests[0].Size).toBe(1);
    expect(result.success && result.data).toMatchObject({ count: 1, chats: [{ conversationId: '19:one@thread.v2' }] });
  });

  it('returns an empty list when nothing matches', async () => {
    mockHttp.mockResolvedValueOnce(ok({ status: 200, headers: new Headers(), data: { Groups: [] } }));

    const result = await invokeTool('teams_find_chat', { query: 'no such chat' });

    expect(result.success && result.data).toMatchObject({ count: 0, exactMatches: 0, chats: [] });
  });

  it('reports a missing sign-in without calling the API', async () => {
    vi.mocked(requireSubstrateTokenAsync).mockResolvedValue(err(createError(ErrorCode.AUTH_REQUIRED, 'Not signed in')));

    const result = await invokeTool('teams_find_chat', { query: 'x' });

    expect(result.success).toBe(false);
    expect(mockHttp).not.toHaveBeenCalled();
  });

  it('rejects an empty query', async () => {
    const result = await invokeTool('teams_find_chat', { query: '' });

    expect(result.success).toBe(false);
    expect(mockHttp).not.toHaveBeenCalled();
  });
});
