/**
 * Lock between processes for the saved session.
 *
 * Several processes can use the same session at once: one MCP server per
 * client, plus CLI runs. A token refresh reads session-state.json, calls the
 * token endpoints and writes the whole file back, and a browser refresh opens
 * the persistent browser profile, which only one process can use at a time.
 * Without a lock, a refresh can write older state over a session that another
 * process has just saved, and a second browser refresh fails to start.
 *
 * The lock is a file created with the `wx` flag, holding the owner's pid. A
 * lock whose process is gone, or that is older than STALE_LOCK_MS, is removed.
 */

import { AsyncLocalStorage } from 'async_hooks';
import { randomUUID } from 'crypto';
import * as fs from 'fs';
import * as path from 'path';
import { CONFIG_DIR } from './session-store.js';
import * as log from '../utils/logger.js';

/**
 * A lock older than this is treated as left behind. A refresh gives up well
 * before: each token request times out after 10 s, and the headless browser
 * stops waiting for Teams after about a minute.
 */
export const STALE_LOCK_MS = 3 * 60 * 1000;

/** How often a waiting process tries to take the lock again. */
const RETRY_MS = 200;

const sleep = (ms: number) => new Promise(resolve => setTimeout(resolve, ms));

function isProcessAlive(pid: number): boolean {
  try {
    process.kill(pid, 0);
    return true;
  } catch (error) {
    // EPERM: the process exists but belongs to another user.
    return (error as NodeJS.ErrnoException).code === 'EPERM';
  }
}

/** Removes the lock file if its owner is gone or it is too old. */
function removeIfStale(lockPath: string): void {
  try {
    const owner = fs.readFileSync(lockPath, 'utf8');
    const age = Date.now() - fs.statSync(lockPath).mtimeMs;
    const pid = Number.parseInt(owner, 10);
    const ownerGone = pid > 0 && !isProcessAlive(pid);
    if (!ownerGone && age <= STALE_LOCK_MS) return;
    // Check again right before removing, in case the lock changed hands meanwhile.
    if (fs.readFileSync(lockPath, 'utf8') !== owner) return;
    fs.unlinkSync(lockPath);
    log.warn('session-lock', `Removed a session lock left by process ${pid || 'unknown'}`);
  } catch {
    // The lock was released meanwhile, or cannot be read: try to take it again.
  }
}

/**
 * Creates a function that runs a task while holding the lock file at
 * `lockPath`. Calls nested inside a running task do not wait for the lock.
 */
export function createProcessLock(lockPath: string) {
  const holding = new AsyncLocalStorage<boolean>();

  async function acquire(): Promise<string | null> {
    const owner = `${process.pid} ${randomUUID()}`;
    try {
      fs.mkdirSync(path.dirname(lockPath), { recursive: true, mode: 0o700 });
      for (;;) {
        try {
          fs.writeFileSync(lockPath, owner, { flag: 'wx', mode: 0o600 });
          return owner;
        } catch (error) {
          if ((error as NodeJS.ErrnoException).code !== 'EEXIST') throw error;
        }
        removeIfStale(lockPath);
        await sleep(RETRY_MS);
      }
    } catch (error) {
      // The lock only adds safety: never let it stop a refresh.
      log.warn('session-lock', `Continuing without the session lock: ${error instanceof Error ? error.message : error}`);
      return null;
    }
  }

  function release(owner: string): void {
    try {
      if (fs.readFileSync(lockPath, 'utf8') === owner) fs.unlinkSync(lockPath);
    } catch {
      // Already removed as stale.
    }
  }

  return async function withLock<T>(task: () => Promise<T>): Promise<T> {
    if (holding.getStore()) return task();
    const owner = await acquire();
    try {
      return await holding.run(true, task);
    } finally {
      if (owner) release(owner);
    }
  };
}

let sessionLock: ReturnType<typeof createProcessLock> | undefined;

/**
 * Runs a task that reads and writes the saved session, or opens the browser
 * profile, while no other process does the same.
 */
export function withSessionLock<T>(task: () => Promise<T>): Promise<T> {
  sessionLock ??= createProcessLock(path.join(CONFIG_DIR, 'session.lock'));
  return sessionLock(task);
}
