import { beforeEach, describe, expect, it, vi } from 'vitest';
import { refreshGraphToken } from './token-refresh.js';
import { refreshTokensViaHttp } from './token-refresh-http.js';
import { extractSubstrateToken, getValidGraphToken } from './token-extractor.js';
import { err, ok, type Result } from '../types/result.js';
import { createError, ErrorCode } from '../types/errors.js';
import { createBrowserContext, closeBrowser } from '../browser/context.js';
import { ensureAuthenticated } from '../browser/auth.js';

vi.mock('./token-refresh-http.js', () => ({ refreshTokensViaHttp: vi.fn() }));
vi.mock('./token-extractor.js', () => ({ extractSubstrateToken: vi.fn(), extractMessageAuth: vi.fn(), getValidGraphToken: vi.fn() }));
vi.mock('./session-store.js', () => ({ clearTokenCache: vi.fn() }));
vi.mock('./session-lock.js', () => ({ withSessionLock: <T>(task: () => Promise<T>) => task() }));
vi.mock('../browser/context.js', () => ({ createBrowserContext: vi.fn(async () => ({ page: {}, context: {} })), closeBrowser: vi.fn() }));
vi.mock('../browser/auth.js', () => ({ ensureAuthenticated: vi.fn() }));

/** A token endpoint refusal, as refreshAccessToken reports it. */
const refused = (detail: string): Result<void> =>
  err(createError(ErrorCode.AUTH_EXPIRED, `Token refresh failed: ${detail}`, { retryable: false }));

/** Mocks refreshTokensViaHttp: Graph fails with `graphFirst` and then works; core HTTP gives `core`. */
function mockExchanges(graphFirst: Result<void>, core: Result<void>): void {
  let graphCalls = 0;
  vi.mocked(refreshTokensViaHttp).mockImplementation(async resource => {
    if (resource === 'graph') return graphCalls++ === 0 ? graphFirst : ok(undefined);
    return core;
  });
}

const graphExchanges = () => vi.mocked(refreshTokensViaHttp).mock.calls.filter(([resource]) => resource === 'graph').length;

beforeEach(() => {
  vi.resetAllMocks();
  vi.mocked(createBrowserContext).mockResolvedValue({ page: {}, context: {} } as never);
  vi.mocked(closeBrowser).mockResolvedValue(undefined);
  vi.mocked(extractSubstrateToken).mockReturnValue({ token: 'substrate', expiry: new Date(Date.now() + 3600000) });
  vi.mocked(getValidGraphToken).mockReturnValue('graph-token');
});

describe('on-demand Graph refresh after the refresh token expired', () => {
  it.each([
    ['the 24-hour limit of a single-page app', 'AADSTS700084: The refresh token was issued to a single page app (SPA), and therefore has a fixed, limited lifetime of 1.00:00:00, which cannot be extended. It is now expired and a new sign in request must be sent by the SPA to the sign in page.'],
    ['inactivity', 'AADSTS700082: The refresh token has expired due to inactivity.'],
    ['a sign-in frequency policy', 'AADSTS70043: The refresh token has expired or is invalid due to sign-in frequency checks by conditional access.'],
  ])('renews the session in the browser and tries Graph again (%s)', async (_, detail) => {
    mockExchanges(refused(detail), refused(detail));

    expect(await refreshGraphToken()).toEqual(ok('graph-token'));
    expect(graphExchanges()).toBe(2);
    expect(ensureAuthenticated).toHaveBeenCalledOnce();
  });

  it('does not open the browser when the core HTTP refresh already works', async () => {
    mockExchanges(refused('AADSTS700084: The refresh token was issued to a single page app (SPA).'), ok(undefined));

    expect(await refreshGraphToken()).toEqual(ok('graph-token'));
    expect(vi.mocked(refreshTokensViaHttp).mock.calls).toEqual([['graph'], [], ['graph']]);
    expect(createBrowserContext).not.toHaveBeenCalled();
  });

  it('keeps the error that does not trigger auto-login when the session cannot be renewed', async () => {
    const expired = refused('AADSTS700084: The refresh token was issued to a single page app (SPA).');
    mockExchanges(expired, expired);
    vi.mocked(ensureAuthenticated).mockRejectedValue(new Error('Silent SSO did not return to Teams.'));

    const result = await refreshGraphToken();

    expect(result).toMatchObject({ ok: false, error: { code: ErrorCode.AUTH_INTERACTION_REQUIRED, retryable: false } });
    expect(vi.mocked(refreshTokensViaHttp).mock.calls).toEqual([['graph'], []]);
  });

  it.each([
    ['a refusal for Graph only', refused('AADSTS50076: Due to a configuration change made by your administrator, you must use multi-factor authentication.')],
    ['an access refusal', err(createError(ErrorCode.ACCESS_DENIED, 'Microsoft Graph access was refused: AADSTS65001'))],
    ['a network error', err(createError(ErrorCode.NETWORK_ERROR, 'Token refresh network error: fetch failed', { retryable: true }))],
  ])('does not renew the session for %s', async (_, failure) => {
    mockExchanges(failure, ok(undefined));

    const result = await refreshGraphToken();

    expect(result.ok).toBe(false);
    expect(vi.mocked(refreshTokensViaHttp).mock.calls).toEqual([['graph']]);
    expect(createBrowserContext).not.toHaveBeenCalled();
  });
});
