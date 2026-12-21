/**
 * CLI exit tests.
 *
 * Each test runs a child process that writes more than a pipe buffer to
 * stdout and then exits, and reads its stdout through a pipe, as
 * `msteams ... --json | jq` does.
 */

import { spawn } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { describe, expect, it } from 'vitest';

const REPO_ROOT = fileURLToPath(new URL('../..', import.meta.url));
const EXIT_MODULE = new URL('./exit.ts', import.meta.url).href;
const SIZE = 512 * 1024;
const TIMEOUT_MS = 20_000;

interface ChildResult {
  bytes: number;
  code: number | null;
}

/**
 * Writes SIZE bytes to stdout, then runs `exit`. The parent reads stdout
 * through a pipe and closes it after `readLimit` bytes.
 */
function runChild(exit: string, readLimit = Infinity): Promise<ChildResult> {
  const script = [
    `import { exitAfterFlush } from ${JSON.stringify(EXIT_MODULE)};`,
    `process.stdout.write('x'.repeat(${SIZE}));`,
    `${exit};`,
  ].join('\n');

  return new Promise((resolve, reject) => {
    const child = spawn(
      process.execPath,
      ['--import', 'tsx', '--input-type=module', '-e', script],
      { cwd: REPO_ROOT, stdio: ['ignore', 'pipe', 'pipe'] },
    );
    let bytes = 0;
    child.stdout.on('data', (chunk: Buffer) => {
      bytes += chunk.length;
      if (bytes >= readLimit) child.stdout.destroy();
    });
    child.on('error', reject);
    child.on('close', code => resolve({ bytes, code }));
  });
}

describe('exitAfterFlush', () => {
  // Pipe writes are synchronous on Windows, so nothing is lost there.
  it.skipIf(process.platform === 'win32')('loses output on a bare process.exit() (guard for the test setup)', async () => {
    const { bytes } = await runChild('process.exit(0)');
    expect(bytes).toBeLessThan(SIZE);
  }, TIMEOUT_MS);

  it.each([
    { name: 'success, exit 0', code: 0 },
    { name: 'tool failure, exit 1', code: 1 },
    { name: 'usage error, exit 2', code: 2 },
  ])('keeps all output and the exit code ($name)', async ({ code }) => {
    const result = await runChild(`exitAfterFlush(${code})`);
    expect(result).toEqual({ bytes: SIZE, code });
  }, TIMEOUT_MS);

  it('still exits when the reader closes the pipe early', async () => {
    const result = await runChild('exitAfterFlush(0)', 1024);
    expect(result.code).toBe(0);
    expect(result.bytes).toBeLessThan(SIZE);
  }, TIMEOUT_MS);
});
