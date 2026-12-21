/**
 * Tests for the lock between processes that share a session.
 */

import { spawn } from 'node:child_process';
import { existsSync, mkdtempSync, readFileSync, rmSync, utimesSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { createProcessLock, STALE_LOCK_MS } from './session-lock.js';

const TIMEOUT_MS = 20_000;
const sleep = (ms: number) => new Promise(resolve => setTimeout(resolve, ms));

let dir: string;
let lockPath: string;

beforeEach(() => {
  dir = mkdtempSync(join(tmpdir(), 'msteams-lock-'));
  lockPath = join(dir, 'session.lock');
});
afterEach(() => rmSync(dir, { recursive: true, force: true }));

/** Runs a short Node script in another process and resolves with its pid once it exits. */
function exitedProcessPid(): Promise<number> {
  return new Promise((resolve, reject) => {
    const child = spawn(process.execPath, ['-e', '']);
    child.on('error', reject);
    child.on('close', () => resolve(child.pid!));
  });
}

/** Another process takes the lock, then releases it after `holdMs`. Resolves once it holds it. */
function holdLockInOtherProcess(holdMs: number): Promise<void> {
  const script = [
    "const fs = require('fs');",
    `fs.writeFileSync(${JSON.stringify(lockPath)}, process.pid + ' other', { flag: 'wx' });`,
    "console.log('held');",
    `setTimeout(() => fs.unlinkSync(${JSON.stringify(lockPath)}), ${holdMs});`,
  ].join('\n');
  return new Promise((resolve, reject) => {
    const child = spawn(process.execPath, ['-e', script], { stdio: ['ignore', 'pipe', 'inherit'] });
    child.on('error', reject);
    child.stdout.once('data', () => resolve());
  });
}

describe('createProcessLock', () => {
  it('runs one task at a time and removes the lock file after', async () => {
    const withLock = createProcessLock(lockPath);
    let running = 0;
    let mostAtOnce = 0;
    const task = async () => {
      running++;
      mostAtOnce = Math.max(mostAtOnce, running);
      await sleep(30);
      running--;
    };

    await Promise.all([withLock(task), withLock(task), withLock(task)]);

    expect(mostAtOnce).toBe(1);
    expect(existsSync(lockPath)).toBe(false);
  });

  it('does not wait for itself in a nested call', async () => {
    const withLock = createProcessLock(lockPath);
    await expect(withLock(() => withLock(async () => 'inner'))).resolves.toBe('inner');
  });

  it('releases the lock when the task fails', async () => {
    const withLock = createProcessLock(lockPath);
    await expect(withLock(async () => { throw new Error('refresh failed'); })).rejects.toThrow('refresh failed');
    expect(existsSync(lockPath)).toBe(false);
  });

  it('waits while another process holds the lock', async () => {
    const withLock = createProcessLock(lockPath);
    await holdLockInOtherProcess(500);

    const start = Date.now();
    const owner = await withLock(async () => readFileSync(lockPath, 'utf8'));

    expect(Date.now() - start).toBeGreaterThanOrEqual(300);
    expect(owner.startsWith(`${process.pid} `)).toBe(true);
  }, TIMEOUT_MS);

  it.each([
    {
      name: 'whose process has exited',
      leave: async () => writeFileSync(lockPath, `${await exitedProcessPid()} gone`),
    },
    {
      name: `older than ${STALE_LOCK_MS / 60_000} minutes`,
      leave: async () => {
        writeFileSync(lockPath, `${process.pid} stuck`);
        const old = (Date.now() - STALE_LOCK_MS - 1000) / 1000;
        utimesSync(lockPath, old, old);
      },
    },
  ])('takes over a lock $name', async ({ leave }) => {
    const withLock = createProcessLock(lockPath);
    await leave();

    const start = Date.now();
    await withLock(async () => {});

    expect(Date.now() - start).toBeLessThan(2000);
    expect(existsSync(lockPath)).toBe(false);
  }, TIMEOUT_MS);

  it('runs the task without the lock when the lock file cannot be created', async () => {
    writeFileSync(join(dir, 'file'), '');
    const withLock = createProcessLock(join(dir, 'file', 'session.lock'));
    await expect(withLock(async () => 'ran')).resolves.toBe('ran');
  });
});
