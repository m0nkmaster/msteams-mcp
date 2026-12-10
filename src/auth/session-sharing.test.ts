/**
 * Tests for several processes that share one saved session, such as one MCP
 * server per client plus CLI runs. Each process here is a real child process
 * with its config directory in a temporary folder.
 */

import { spawn } from 'node:child_process';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';

const REPO_ROOT = fileURLToPath(new URL('../..', import.meta.url));
const STORE_MODULE = new URL('./session-store.ts', import.meta.url).href;
const HTTP_REFRESH_MODULE = new URL('./token-refresh-http.ts', import.meta.url).href;
const TIMEOUT_MS = 30_000;

let home: string;

beforeEach(() => {
  home = mkdtempSync(join(tmpdir(), 'msteams-shared-'));
});
afterEach(() => rmSync(home, { recursive: true, force: true }));

/** Runs an ES module script in a child process that uses `home` for its session, and parses its JSON output. */
function runProcess<T>(script: string): Promise<T> {
  return new Promise((resolve, reject) => {
    const child = spawn(
      process.execPath,
      ['--import', 'tsx', '--input-type=module', '-e', script],
      // The config directory is under HOME, or APPDATA on Windows.
      { cwd: REPO_ROOT, env: { ...process.env, HOME: home, APPDATA: home }, stdio: ['ignore', 'pipe', 'pipe'] },
    );
    let stdout = '';
    let stderr = '';
    child.stdout.on('data', chunk => { stdout += chunk; });
    child.stderr.on('data', chunk => { stderr += chunk; });
    child.on('error', reject);
    child.on('close', code => {
      if (code === 0) resolve(JSON.parse(stdout) as T);
      else reject(new Error(`child exited with ${code}: ${stderr}`));
    });
  });
}

/** Script lines that define `session`, a saved session with an MSAL refresh token. */
function sessionScript(refreshToken: string): string {
  return `
    const localStorage = [
      { name: 'rt', value: JSON.stringify({ credentialType: 'RefreshToken', homeAccountId: 'account', environment: 'login.windows.net', clientId: 'client', secret: ${JSON.stringify(refreshToken)} }) },
      { name: 'at', value: JSON.stringify({ credentialType: 'AccessToken', homeAccountId: 'account', environment: 'login.windows.net', clientId: 'client', realm: 'tenant', target: 'x', secret: 'old', expiresOn: '0' }) },
    ];
    const session = { cookies: [], origins: [{ origin: 'https://teams.microsoft.com', localStorage }] };
  `;
}

function seedSession(refreshToken: string): Promise<unknown> {
  return runProcess(`
    const { writeSessionState } = await import(${JSON.stringify(STORE_MODULE)});
    ${sessionScript(refreshToken)}
    writeSessionState(session);
    console.log('{}');
  `);
}

describe('a session shared by several processes', () => {
  it('never shows a partial file to a process reading it while another saves it', async () => {
    await seedSession('rt-0');
    const runFor = 1500;

    // A partial file fails to parse, and readSessionState() then reports no session.
    const [writer, reader] = await Promise.all([
      runProcess<{ writes: number }>(`
        const { writeSessionState } = await import(${JSON.stringify(STORE_MODULE)});
        ${sessionScript('rt-0')}
        let writes = 0;
        for (const end = Date.now() + ${runFor}; Date.now() < end; writes++) writeSessionState(session);
        console.log(JSON.stringify({ writes }));
      `),
      runProcess<{ reads: number; partial: number }>(`
        const { readFileSync } = await import('node:fs');
        const { SESSION_STATE_PATH } = await import(${JSON.stringify(STORE_MODULE)});
        let reads = 0, partial = 0;
        for (const end = Date.now() + ${runFor}; Date.now() < end; reads++) {
          try { JSON.parse(readFileSync(SESSION_STATE_PATH, 'utf8')); } catch { partial++; }
        }
        console.log(JSON.stringify({ reads, partial }));
      `),
    ]);

    expect(writer.writes).toBeGreaterThan(0);
    expect(reader.reads).toBeGreaterThan(0);
    expect(reader.partial).toBe(0);
  }, TIMEOUT_MS);

  it('refreshes in turn, each process starting from the session the other saved', async () => {
    await seedSession('rt-0');

    // Each process runs an HTTP refresh against a fake token endpoint that is slow
    // enough for the two refreshes to overlap, and records the refresh tokens it sent.
    const refresh = (name: string) => runProcess<{ name: string; sent: string[] }>(`
      const sent = [];
      globalThis.fetch = async (url, init) => {
        await new Promise(resolve => setTimeout(resolve, 300));
        if (!String(url).includes('/oauth2/')) return new Response('{}', { status: 500 });
        sent.push(new URLSearchParams(String(init.body)).get('refresh_token'));
        const body = { access_token: 'access', refresh_token: '${name}-' + sent.length, token_type: 'Bearer', expires_in: 3600, scope: 'x' };
        return new Response(JSON.stringify(body));
      };
      const { refreshTokensViaHttp } = await import(${JSON.stringify(HTTP_REFRESH_MODULE)});
      const result = await refreshTokensViaHttp();
      if (!result.ok) throw new Error(result.error.message);
      console.log(JSON.stringify({ name: '${name}', sent }));
    `);

    const results = await Promise.all([refresh('a'), refresh('b')]);
    const first = results.find(result => result.sent[0] === 'rt-0');
    const second = results.find(result => result !== first);

    // Without a lock both start from rt-0, and the last one to save drops the other's tokens.
    expect(first).toBeDefined();
    expect(second?.sent[0]).toBe(`${first!.name}-${first!.sent.length}`);
  }, TIMEOUT_MS);
});
