import { beforeEach, describe, expect, it, vi } from 'vitest';

vi.mock('./token-extractor.js', () => ({
  extractSubstrateToken: vi.fn(),
  extractMessageAuth: vi.fn(),
}));

vi.mock('./session-store.js', () => ({
  clearTokenCache: vi.fn(),
}));

vi.mock('./session-lock.js', () => ({ withSessionLock: <T>(task: () => Promise<T>) => task() }));
vi.mock('../browser/context.js', () => ({ createBrowserContext: vi.fn(), closeBrowser: vi.fn() }));
vi.mock('../browser/auth.js', () => ({ ensureAuthenticated: vi.fn() }));

vi.mock('./token-refresh-http.js', () => ({
  refreshTokensViaHttp: vi.fn(),
}));

import { refreshTokensViaBrowser } from './token-refresh.js';
import { extractMessageAuth, extractSubstrateToken } from './token-extractor.js';
import { refreshTokensViaHttp } from './token-refresh-http.js';
import { createBrowserContext } from '../browser/context.js';
import { ensureAuthenticated } from '../browser/auth.js';

describe('refreshTokensViaBrowser', () => {
  beforeEach(() => {
    vi.clearAllMocks();
  });

  it('uses HTTP refresh after the cached access token has expired', async () => {
    const refreshedExpiry = new Date(Date.now() + 60 * 60 * 1000);

    vi.mocked(extractSubstrateToken)
      .mockReturnValueOnce({ token: 'refreshed-access-token', expiry: refreshedExpiry });
    vi.mocked(refreshTokensViaHttp).mockResolvedValue({ ok: true, value: undefined });

    const result = await refreshTokensViaBrowser();

    expect(refreshTokensViaHttp).toHaveBeenCalledOnce();
    expect(createBrowserContext).not.toHaveBeenCalled();
    expect(result.ok).toBe(true);
  });

  describe('after a browser refresh', () => {
    const substrate = { token: 'browser-access-token', expiry: new Date(Date.now() + 60 * 60 * 1000) };

    beforeEach(() => {
      vi.mocked(refreshTokensViaHttp)
        .mockResolvedValueOnce({ ok: false, error: { code: 'AUTH_EXPIRED', message: 'AADSTS700084', retryable: false } } as never)
        .mockResolvedValue({ ok: true, value: undefined });
      vi.mocked(createBrowserContext).mockResolvedValue({ page: {}, context: {} } as never);
      vi.mocked(ensureAuthenticated).mockResolvedValue(undefined);
      vi.mocked(extractSubstrateToken).mockReturnValue(substrate);
    });

    it('mints the messaging cookies over HTTP when the web client left none', async () => {
      vi.mocked(extractMessageAuth).mockReturnValue(null);

      const result = await refreshTokensViaBrowser();

      expect(createBrowserContext).toHaveBeenCalledOnce();
      expect(refreshTokensViaHttp).toHaveBeenCalledTimes(2);
      expect(result.ok).toBe(true);
    });

    it('keeps the messaging cookies the web client left', async () => {
      vi.mocked(extractMessageAuth).mockReturnValue({ skypeToken: 's', authToken: 'a', userMri: '8:orgid:u' });

      const result = await refreshTokensViaBrowser();

      expect(refreshTokensViaHttp).toHaveBeenCalledOnce();
      expect(result.ok).toBe(true);
    });
  });
});
