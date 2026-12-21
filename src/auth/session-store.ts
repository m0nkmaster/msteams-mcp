/**
 * Secure session state storage.
 * 
 * Handles reading and writing session state with:
 * - Encryption at rest
 * - Restricted file permissions
 * - Automatic migration from plaintext
 * 
 * Session files are stored in a user-specific config directory (~/.teams-mcp-server/)
 * to ensure consistency regardless of how the server is invoked (npx, global install, etc.).
 */

import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { encrypt, decrypt } from './crypto.js';
import { decodeJwtPayload } from '../utils/parsers-people.js';
import { decryptStorageState } from './msal-cache-crypto.js';
import { SESSION_EXPIRY_HOURS, TEAMS_HOSTS } from '../constants.js';
import * as log from '../utils/logger.js';

/**
 * User-specific config directory for teams-mcp-server.
 * - Windows: %APPDATA%\teams-mcp-server\
 * - macOS/Linux: ~/.teams-mcp-server/
 */
export const CONFIG_DIR = process.platform === 'win32'
  ? path.join(process.env.APPDATA || path.join(os.homedir(), 'AppData', 'Roaming'), 'teams-mcp-server')
  : path.join(os.homedir(), '.teams-mcp-server');
export const SESSION_STATE_PATH = path.join(CONFIG_DIR, 'session-state.json');
export const TOKEN_CACHE_PATH = path.join(CONFIG_DIR, 'token-cache.json');

/** File permission mode: owner read/write only. */
const SECURE_FILE_MODE = 0o600;

/**
 * Ensures the config directory exists with secure permissions.
 */
export function ensureConfigDir(): void {
  fs.mkdirSync(CONFIG_DIR, { recursive: true, mode: 0o700 });
}

/** Session state as stored by Playwright. */
export interface SessionState {
  /** Persistent profile selected by a successful interactive recovery. */
  browserProfile?: string;
  cookies: Array<{
    name: string;
    value: string;
    domain?: string;
    path?: string;
    expires?: number;
    httpOnly?: boolean;
    secure?: boolean;
    sameSite?: 'Strict' | 'Lax' | 'None';
  }>;
  origins: Array<{
    origin: string;
    localStorage: Array<{ name: string; value: string }>;
  }>;
}

/** Token cache structure. */
export interface TokenCache {
  substrateToken: string;
  substrateTokenExpiry: number;
  extractedAt: number;
}

/**
 * Writes data securely with encryption and file permissions.
 */
function writeSecure(filePath: string, data: unknown): void {
  const json = JSON.stringify(data, null, 2);
  const encrypted = encrypt(json);

  // Write a temporary file, then rename it over the old one. Another process
  // reading at the same time gets the old file or the new one, never a partial
  // file that it would take for a missing session.
  const tempPath = `${filePath}.${process.pid}.tmp`;
  try {
    fs.writeFileSync(tempPath, JSON.stringify(encrypted, null, 2), {
      mode: SECURE_FILE_MODE,
      encoding: 'utf8',
    });
    fs.renameSync(tempPath, filePath);
  } catch (error) {
    try {
      fs.unlinkSync(tempPath);
    } catch {
      // Not created: report the original error.
    }
    throw error;
  }
}

/**
 * Reads and decrypts data. Returns null if missing or undecryptable
 * (different machine, corrupted).
 */
function readSecure<T>(filePath: string): T | null {
  if (!fs.existsSync(filePath)) return null;
  try {
    return JSON.parse(decrypt(JSON.parse(fs.readFileSync(filePath, 'utf8')))) as T;
  } catch (error) {
    log.error('session-store', `Failed to read ${filePath}: ${error instanceof Error ? error.message : error}`);
    return null;
  }
}

/**
 * Checks if session state file exists.
 */
export function hasSessionState(): boolean {
  return fs.existsSync(SESSION_STATE_PATH);
}

/**
 * Reads the session state.
 */
export function readSessionState(): SessionState | null {
  const state = readSecure<SessionState>(SESSION_STATE_PATH);
  // Sessions saved before MSAL v4 decryption was added may still hold
  // encrypted entries next to their key cookie; decrypt them in memory.
  if (state) decryptStorageState(state);
  return state;
}

/**
 * Writes the session state securely.
 */
export function writeSessionState(state: SessionState): void {
  ensureConfigDir();
  writeSecure(SESSION_STATE_PATH, state);
}

/**
 * Deletes the session state file.
 */
export function clearSessionState(): void {
  if (fs.existsSync(SESSION_STATE_PATH)) {
    fs.unlinkSync(SESSION_STATE_PATH);
  }
}

/**
 * Deletes everything stored locally: browser profile (cookies, MSAL caches,
 * every account ever signed in), session state and token cache.
 */
export function clearAllLocalData(): void {
  fs.rmSync(CONFIG_DIR, { recursive: true, force: true });
}

/**
 * Gets the age of the session state in hours.
 */
export function getSessionAge(): number | null {
  if (!hasSessionState()) {
    return null;
  }

  const stats = fs.statSync(SESSION_STATE_PATH);
  const ageMs = Date.now() - stats.mtimeMs;
  return ageMs / (1000 * 60 * 60);
}

/**
 * Checks if session is likely expired (>12 hours old).
 */
export function isSessionLikelyExpired(): boolean {
  const age = getSessionAge();
  if (age === null) return true;
  return age > SESSION_EXPIRY_HOURS;
}

/**
 * Reads the token cache.
 */
export function readTokenCache(): TokenCache | null {
  return readSecure<TokenCache>(TOKEN_CACHE_PATH);
}

/**
 * Writes the token cache securely.
 */
export function writeTokenCache(cache: TokenCache): void {
  ensureConfigDir();
  writeSecure(TOKEN_CACHE_PATH, cache);
}

/**
 * Clears the token cache.
 */
export function clearTokenCache(): void {
  if (fs.existsSync(TOKEN_CACHE_PATH)) {
    fs.unlinkSync(TOKEN_CACHE_PATH);
  }
}

/**
 * Known Teams origins (personal, commercial and government).
 * Used to find the correct origin in session state.
 */
const TEAMS_ORIGINS = TEAMS_HOSTS.map(host => `https://${host}`);

/**
 * Returns true if localStorage has a SubstrateSearch MSAL token entry.
 */
function substrateTokenStatus(
  localStorage: SessionState['origins'][number]['localStorage'] | undefined
): 'live' | 'stale' | undefined {
  let stale: 'stale' | undefined;
  for (const item of localStorage ?? []) {
    try {
      const entry = JSON.parse(item.value) as { target?: string; secret?: string };
      if (
        entry.target?.toLowerCase().includes('substratesearch') &&
        typeof entry.secret === 'string' &&
        entry.secret.startsWith('ey')
      ) {
        const exp = decodeJwtPayload(entry.secret)?.exp;
        if (typeof exp === 'number' && exp * 1000 > Date.now()) return 'live';
        stale = 'stale';
      }
    } catch {
      // ignore non-JSON localStorage values
    }
  }
  return stale;
}

/**
 * Gets the Teams origin from session state.
 * Checks multiple known Teams domains to support government clouds.
 *
 * Prefers an origin that has a SubstrateSearch token so Outlook/email and
 * Substrate search keep working when both teams.cloud.microsoft and
 * teams.microsoft.com are present in the saved session (common after the
 * New Teams host migration).
 */
export function getTeamsOrigin(state: SessionState): SessionState['origins'][number] | null {
  if (!state.origins) return null;

  let staleOrigin: SessionState['origins'][number] | undefined;
  for (const origin of state.origins) {
    if (!TEAMS_ORIGINS.includes(origin.origin)) continue;
    const status = substrateTokenStatus(origin.localStorage);
    if (status === 'live') return origin;
    if (status === 'stale') staleOrigin ??= origin;
  }
  if (staleOrigin) return staleOrigin;

  // Try known Teams origins in priority order
  for (const knownOrigin of TEAMS_ORIGINS) {
    const origin = state.origins.find(o => o.origin === knownOrigin);
    if (origin) return origin;
  }

  return null;
}
