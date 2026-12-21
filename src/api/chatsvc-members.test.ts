import { describe, it, expect, vi, beforeEach } from 'vitest';
import { httpRequest } from '../utils/http.js';
import { ok, err, type Result } from '../types/result.js';
import { ErrorCode, createError } from '../types/errors.js';
import { resolveProfiles } from './profile-api.js';
import { getChatMembers } from './chatsvc-members.js';

const ME = '8:orgid:me-guid';
const ANA = '8:orgid:ana-guid';
const BRUNO = '8:orgid:bruno-guid';
const BOT = '28:bot-guid';
const GROUP = '19:abc@thread.v2';
const MESSAGE = '1700000002000';

vi.mock('../utils/http.js', () => ({ httpRequest: vi.fn() }));
vi.mock('./profile-api.js', () => ({ resolveProfiles: vi.fn(), resolveNames: vi.fn() }));
vi.mock('../utils/auth-guards.js', () => ({
  requireMessageAuthWithConfig: () => ok({
    auth: { skypeToken: 'skype', authToken: 'auth', userMri: ME }, region: 'amer', baseUrl: 'https://teams.microsoft.com',
  }),
}));

const respond = (data: object) => ok({ status: 200, headers: new Headers(), data });
const positions = (byMri: Record<string, string>) => respond({
  consumptionhorizons: Object.entries(byMri).map(([id, consumptionhorizon]) => ({ id, consumptionhorizon })),
});

/** Answers the roster and the read positions. */
function teamsReturns(members: string[], horizons: Result<unknown>, threadType = 'chat') {
  vi.mocked(httpRequest).mockImplementation(async url => (url.endsWith('/consumptionhorizons')
    ? horizons
    : respond({ members: members.map(id => ({ id })), properties: { threadType } })) as never);
}

beforeEach(() => {
  vi.clearAllMocks();
  vi.mocked(resolveProfiles).mockResolvedValue(ok({
    profiles: new Map([[ANA, { mri: ANA, displayName: 'Ana Souza', email: 'ana@contoso.com', jobTitle: 'Engineer' }]]),
    unresolved: 0,
  }));
});

describe('getChatMembers', () => {
  it('returns who each member is and the last message they read', async () => {
    teamsReturns([ME, ANA, BOT], positions({
      [ME]: `${MESSAGE};1700000002500;7345678901234567890`,
      [ANA]: `${MESSAGE};1700000009000;7345678901234567890`,
    }));

    const result = await getChatMembers(GROUP);

    expect(result.ok && result.value).toEqual({
      conversationId: GROUP,
      memberCount: 3,
      members: [
        { mri: ME, isMe: true, lastReadMessageId: MESSAGE, lastReadTime: '2023-11-14T22:13:22.500Z' },
        { mri: ANA, displayName: 'Ana Souza', email: 'ana@contoso.com', jobTitle: 'Engineer', lastReadMessageId: MESSAGE, lastReadTime: '2023-11-14T22:13:29.000Z' },
        { mri: BOT, isBot: true },
      ],
    });
  });

  it.each<{ name: string; position: Record<string, string>; want?: boolean }>([
    { name: 'this message', position: { [ANA]: `${MESSAGE};1700000009000;1` }, want: true },
    { name: 'a later message', position: { [ANA]: '1700000003000;1700000009000;1' }, want: true },
    { name: 'only an earlier message', position: { [ANA]: '1700000001000;1700000009000;1' }, want: false },
    { name: 'an unknown message (no position)', position: {}, want: undefined },
    { name: 'an unknown message (empty position)', position: { [ANA]: '0;0;0' }, want: undefined },
  ])('sets hasRead to $want when a person read $name', async ({ position, want }) => {
    teamsReturns([ANA], positions(position));
    const result = await getChatMembers(GROUP, { messageId: MESSAGE });
    expect(result.ok && result.value.members[0].hasRead).toBe(want);
  });

  it.each<{ name: string; horizons: Result<unknown>; want: string }>([
    { name: 'a chat without read positions', horizons: positions({}), want: 'No read position for 2 of the members shown' },
    // Never an auth error: that would make the server log in again.
    { name: 'a 403', horizons: err(createError(ErrorCode.AUTH_REQUIRED, 'HTTP 403')), want: '(HTTP 403)' },
  ])('still lists the members, with a note, for $name', async ({ horizons, want }) => {
    teamsReturns([ANA, BRUNO, BOT], horizons);
    const result = await getChatMembers(GROUP, { messageId: MESSAGE });
    expect(result).toMatchObject({ ok: true, value: { memberCount: 3, notes: [expect.stringContaining(want)] } });
  });

  it('still lists the members when the names cannot be looked up', async () => {
    vi.mocked(resolveProfiles).mockResolvedValue(err(createError(ErrorCode.API_ERROR, 'HTTP 500')));
    teamsReturns([ANA], positions({ [ANA]: `${MESSAGE};1700000009000;1` }));
    expect(await getChatMembers(GROUP)).toMatchObject({
      ok: true, value: { members: [{ mri: ANA }], notes: ['Could not look up the names: HTTP 500'] },
    });
  });

  it('cuts the list at the limit and says so', async () => {
    teamsReturns([ANA, BRUNO], positions({ [ANA]: `${MESSAGE};1700000009000;1` }));
    expect(await getChatMembers(GROUP, { limit: 1 })).toMatchObject({
      ok: true, value: { memberCount: 2, members: [{ mri: ANA }], notes: [expect.stringContaining('Showing 1 of 2 members')] },
    });
    expect(resolveProfiles).toHaveBeenCalledWith([ANA]);
  });

  it.each([
    { name: 'by its thread type', id: GROUP, threadType: 'topic' },
    { name: 'by its ID', id: '19:abc@thread.tacv2', threadType: 'chat' },
  ])('refuses a channel, recognised $name', async ({ id, threadType }) => {
    teamsReturns([ME], positions({}), threadType);
    expect(await getChatMembers(id)).toMatchObject({ ok: false, error: { code: ErrorCode.INVALID_INPUT } });
  });
});
