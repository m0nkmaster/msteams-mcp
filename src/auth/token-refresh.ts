/**
 * Token refresh orchestrator.
 * 
 * Tries HTTP-based refresh first (direct OAuth2 token endpoint call, ~100ms),
 * then falls back to headless browser refresh (~8s) if HTTP fails.
 * 
 * HTTP refresh works by extracting the MSAL refresh token from session state
 * and exchanging it for new access tokens via Azure AD's token endpoint.
 * This works identically for standard Microsoft login and corporate SSO
 * (ADFS/Okta federation) — refresh tokens are standard Azure AD tokens
 * regardless of how the user originally authenticated.
 * 
 * Browser fallback covers cases where:
 * - The refresh token has expired (typically after days/weeks of inactivity)
 * - Conditional Access policies require interactive auth
 * - The MSAL cache format has changed unexpectedly
 * 
 * First login always requires a browser — there's no refresh token to use yet.
 */

import { ErrorCode, createError } from '../types/errors.js';
import { type Result, ok, err } from '../types/result.js';
import {
  extractMessageAuth,
  extractSubstrateToken,
  getValidAssignmentsToken,
  getValidGraphToken,
} from './token-extractor.js';
import { clearTokenCache } from './session-store.js';
import { refreshTokensViaHttp, type OnDemandResource } from './token-refresh-http.js';
import { withSessionLock } from './session-lock.js';
import { createBrowserContext, closeBrowser } from '../browser/context.js';
import { ensureAuthenticated } from '../browser/auth.js';
import * as log from '../utils/logger.js';

/**
 * Serialize refreshes because both HTTP and browser flows replace session state.
 * The session lock does the same across processes that share the session.
 */
let refreshQueue: Promise<unknown> = Promise.resolve();
let coreRefresh: Promise<Result<void>> | undefined;

function serializeRefresh<T>(refresh: () => Promise<T>): Promise<T> {
  const locked = () => withSessionLock(refresh);
  const pending = refreshQueue.then(locked, locked);
  refreshQueue = pending.then(() => undefined, () => undefined);
  return pending;
}

/** Refresh core Teams credentials, with browser fallback. */
export function refreshTokensViaBrowser(): Promise<Result<void>> {
  if (!coreRefresh) {
    coreRefresh = serializeRefresh(refreshCoreTokens).finally(() => { coreRefresh = undefined; });
  }
  return coreRefresh;
}

/**
 * Token endpoint errors that mean the refresh token itself has expired: the
 * fixed 24-hour lifetime of a single-page app's token (AADSTS700084),
 * inactivity (AADSTS700082) or a sign-in frequency policy (AADSTS70043). They
 * are not about one resource: the core refresh fails the same way.
 */
const EXPIRED_REFRESH_TOKEN = /AADSTS(?:700084|700082|70043)\b/;

/**
 * Acquire an optional resource's token on demand with a single HTTP exchange.
 * A failure of the optional resource alone never launches a browser or
 * refreshes core credentials, and no failure returns an error that would
 * trigger the server's auto-login. When the refresh token itself has expired,
 * the core session is renewed (as the next core call would do), then the
 * exchange is tried once more with the new refresh token.
 */
async function refreshOnDemandToken(resource: OnDemandResource, label: string, getValid: () => string | null): Promise<Result<string>> {
  const exchange = () => serializeRefresh(() => refreshTokensViaHttp(resource));
  let result = await exchange();
  if (!result.ok && result.error.code === ErrorCode.AUTH_EXPIRED && EXPIRED_REFRESH_TOKEN.test(result.error.message)) {
    const core = await refreshTokensViaBrowser();
    if (core.ok) result = await exchange();
    else log.warn('token-refresh', `${label}: could not renew the session after the refresh token expired: ${core.error.message}`);
  }
  if (!result.ok && (result.error.code === ErrorCode.AUTH_EXPIRED || result.error.code === ErrorCode.AUTH_REQUIRED)) {
    return err(createError(ErrorCode.AUTH_INTERACTION_REQUIRED,
      `${label} could not be authorized: ${result.error.message}`,
      { retryable: false }));
  }
  if (!result.ok) return result;
  const token = getValid();
  return token ? ok(token) : err(createError(ErrorCode.API_ERROR,
    `${label} token exchange did not return a valid token for the ${label} service.`,
    { retryable: false }));
}

/** Acquire the optional EDU Assignments token. */
export function refreshAssignmentsToken(): Promise<Result<string>> {
  return refreshOnDemandToken('assignments', 'Assignments', getValidAssignmentsToken);
}

/** Acquire the optional Microsoft Graph token (used for file downloads). */
export function refreshGraphToken(): Promise<Result<string>> {
  return refreshOnDemandToken('graph', 'Microsoft Graph', getValidGraphToken);
}

async function refreshCoreTokens(): Promise<Result<void>> {
  // ── Strategy 1: HTTP refresh (fast, no browser needed) ──────────────
  // An expired access token does not block this: the MSAL refresh token in
  // session state is sufficient to acquire new resource tokens.
  const httpResult = await refreshTokensViaHttp();
  if (httpResult.ok && extractSubstrateToken()) return ok(undefined);

  const httpFailure = httpResult.ok
    ? 'HTTP refresh reported success but no valid Substrate token found'
    : `HTTP refresh failed: ${httpResult.error.message}`;
  log.warn('token-refresh', `Falling back to browser after HTTP refresh: ${httpFailure}`);

  // ── Strategy 2: Browser refresh (fallback) ──────────────────────────
  const browser = await refreshViaHeadlessBrowser();
  if (!browser.ok) return err({ ...browser.error, message: `${httpFailure}\n${browser.error.message}` });

  // ── Messaging cookies ───────────────────────────────────────────────
  // The web client does not always leave skypetoken_asm and authtoken in its
  // cookies. The refresh token the browser sign-in just obtained mints both.
  if (!extractMessageAuth()) {
    const messaging = await refreshTokensViaHttp();
    if (!messaging.ok) log.warn('token-refresh', `Messaging cookies not renewed after browser refresh: ${messaging.error.message}`);
  }
  return browser;
}

/**
 * Opens a headless browser with the persistent profile and lets MSAL
 * silently refresh tokens using its session cookies.
 */
async function refreshViaHeadlessBrowser(): Promise<Result<void>> {
  let manager: Awaited<ReturnType<typeof createBrowserContext>> | null = null;

  try {
    manager = await createBrowserContext({ headless: true });

    // headless: true fails fast if user interaction is required
    await ensureAuthenticated(manager.page, manager.context,
      msg => log.debug('token-refresh', msg), false, true);

    // ensureAuthenticated already saved the session
    await closeBrowser(manager);
    manager = null;
    clearTokenCache();

    if (!extractSubstrateToken()) {
      return err(createError(
        ErrorCode.AUTH_EXPIRED,
        'Browser refresh yielded no valid Substrate token.',
      ));
    }
    return ok(undefined);
  } catch (error) {
    if (manager) {
      await closeBrowser(manager).catch(() => {});
    }
    const message = error instanceof Error ? error.message : 'Unknown error';
    return err(createError(
      ErrorCode.UNKNOWN,
      `Token refresh via browser failed: ${message}. Call teams_login to re-authenticate.`,
    ));
  }
}
