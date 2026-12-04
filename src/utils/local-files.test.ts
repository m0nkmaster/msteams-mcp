import { describe, it, expect, beforeEach, afterEach, vi } from 'vitest';
import { mkdir, mkdtemp, rm, symlink, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { delimiter, join } from 'node:path';
import { ErrorCode } from '../types/errors.js';
import { UPLOAD_ROOTS_ENV } from '../constants.js';
import { openLocalUpload, parseUploadRoots, toDriveFileName, type LocalUploadFile } from './local-files.js';

const configDir = vi.hoisted(() => `${process.env.TMPDIR ?? '/tmp'}/local-files-config-${process.pid}`);
vi.mock('../auth/session-store.js', () => ({ CONFIG_DIR: configDir }));

let dir: string;
let allowed: string;
let outside: string;
const opened: LocalUploadFile[] = [];

async function openOk(path: string, options?: Parameters<typeof openLocalUpload>[1]): Promise<LocalUploadFile> {
  const result = await openLocalUpload(path, options);
  if (!result.ok) throw new Error(result.error.message);
  opened.push(result.value);
  return result.value;
}

beforeEach(async () => {
  dir = await mkdtemp(join(tmpdir(), 'local-files-'));
  allowed = join(dir, 'allowed');
  outside = join(dir, 'outside');
  await mkdir(allowed);
  await mkdir(outside);
  await writeFile(join(allowed, 'report.pdf'), 'pdf bytes');
  await writeFile(join(outside, 'secret.txt'), 'secret');
});

afterEach(async () => {
  await Promise.all(opened.splice(0).map(f => f.close().catch(() => {})));
  await rm(dir, { recursive: true, force: true });
  await rm(configDir, { recursive: true, force: true });
});

describe('openLocalUpload', () => {
  it('opens a regular file and reads it by range', async () => {
    const file = await openOk(join(allowed, 'report.pdf'));
    expect(file).toMatchObject({ name: 'report.pdf', size: 9 });
    expect((await file.read(4, 5)).toString()).toBe('bytes');
  });

  it('fails a read past the end instead of returning zero-filled bytes', async () => {
    const file = await openOk(join(allowed, 'report.pdf'));
    await expect(file.read(5, 10)).rejects.toThrow(/changed while it was being uploaded/);
  });

  it.each([
    ['a relative path', 'report.pdf', /must be absolute/],
    ['a missing file', '/nonexistent/file.txt', /Cannot access/],
    ['a directory', '__DIR__', /not a regular file/],
    ['a device', '/dev/null', /not a regular file/],
  ])('rejects %s', async (_label, path, message) => {
    const result = await openLocalUpload(path === '__DIR__' ? allowed : path);
    expect(result.ok).toBe(false);
    if (!result.ok) {
      expect(result.error.code).toBe(ErrorCode.INVALID_INPUT);
      expect(result.error.message).toMatch(message);
    }
  });

  it('rejects a file over the size limit', async () => {
    const result = await openLocalUpload(join(allowed, 'report.pdf'), { maxBytes: 8 });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error.message).toMatch(/is 9 bytes; the limit is 8 bytes/);
  });

  it("always refuses the server's own data directory, even inside a root", async () => {
    await mkdir(configDir, { recursive: true });
    await writeFile(join(configDir, 'session-state.json'), 'encrypted');
    const result = await openLocalUpload(join(configDir, 'session-state.json'), { roots: [configDir] });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error.message).toMatch(/own data directory/);
  });

  describe('without upload roots', () => {
    it.each([
      ['a hidden directory', ['.ssh', 'id_ed25519']],
      ['a hidden file', ['.env']],
    ])('refuses a file in %s', async (_label, parts) => {
      await mkdir(join(allowed, ...parts.slice(0, -1)), { recursive: true });
      await writeFile(join(allowed, ...parts), 'secret');
      const result = await openLocalUpload(join(allowed, ...parts));
      expect(result.ok).toBe(false);
      if (!result.ok) expect(result.error.message).toMatch(/hidden file or directory/);
    });

    it('refuses an innocent-looking symlink to a hidden file', async () => {
      await mkdir(join(outside, '.aws'));
      await writeFile(join(outside, '.aws', 'credentials'), 'secret');
      await symlink(join(outside, '.aws', 'credentials'), join(allowed, 'notes.txt'));
      const result = await openLocalUpload(join(allowed, 'notes.txt'));
      expect(result.ok).toBe(false);
    });

    it('allows a hidden path once it is inside a configured root', async () => {
      await mkdir(join(allowed, '.config'));
      await writeFile(join(allowed, '.config', 'shared.txt'), 'ok');
      await expect(openOk(join(allowed, '.config', 'shared.txt'), { roots: [allowed] })).resolves.toMatchObject({ size: 2 });
    });
  });

  describe('with upload roots', () => {
    it('allows a file inside a root', async () => {
      await expect(openOk(join(allowed, 'report.pdf'), { roots: [allowed] })).resolves.toMatchObject({ size: 9 });
    });

    it('rejects a file outside every root', async () => {
      const result = await openLocalUpload(join(outside, 'secret.txt'), { roots: [allowed] });
      expect(result.ok).toBe(false);
      if (!result.ok) expect(result.error.message).toContain(UPLOAD_ROOTS_ENV);
    });

    it('rejects ../ traversal out of a root', async () => {
      const result = await openLocalUpload(join(allowed, '..', 'outside', 'secret.txt'), { roots: [allowed] });
      expect(result.ok).toBe(false);
    });

    it('rejects a symlink inside a root that points outside it', async () => {
      const link = join(allowed, 'innocent.txt');
      await symlink(join(outside, 'secret.txt'), link);
      const result = await openLocalUpload(link, { roots: [allowed] });
      expect(result.ok).toBe(false);
      if (!result.ok) expect(result.error.message).toContain('outside the directories');
    });

    it('allows a symlink that stays inside a root, uploading under the link name', async () => {
      const link = join(allowed, 'alias.pdf');
      await symlink(join(allowed, 'report.pdf'), link);
      await expect(openOk(link, { roots: [allowed] })).resolves.toMatchObject({ name: 'alias.pdf', size: 9 });
    });

    it('does not treat a sibling with a shared prefix as inside', async () => {
      await mkdir(`${allowed}-evil`);
      await writeFile(join(`${allowed}-evil`, 'x.txt'), 'x');
      const result = await openLocalUpload(join(`${allowed}-evil`, 'x.txt'), { roots: [allowed] });
      expect(result.ok).toBe(false);
    });

    it('fails closed when no root exists', async () => {
      const result = await openLocalUpload(join(allowed, 'report.pdf'), { roots: [join(dir, 'missing')] });
      expect(result.ok).toBe(false);
    });
  });
});

describe('parseUploadRoots', () => {
  it('returns null (no restriction) when unset or blank', () => {
    expect(parseUploadRoots(undefined)).toEqual({ ok: true, value: null });
    expect(parseUploadRoots('  ')).toEqual({ ok: true, value: null });
  });

  it('splits on the platform delimiter and drops empty entries', () => {
    expect(parseUploadRoots(['/a', '', ' /b '].join(delimiter))).toEqual({ ok: true, value: ['/a', '/b'] });
  });

  it('rejects relative entries', () => {
    const result = parseUploadRoots(['/a', 'docs'].join(delimiter));
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error.message).toContain('"docs"');
  });
});

describe('toDriveFileName', () => {
  it('replaces characters OneDrive rejects and keeps the extension', () => {
    expect(toDriveFileName('a:b*c?.txt')).toBe('a_b_c_.txt');
    expect(toDriveFileName('tab\there.md')).toBe('tab_here.md');
  });

  it('drops trailing dots and spaces, falling back to a placeholder', () => {
    expect(toDriveFileName('notes. ')).toBe('notes');
    expect(toDriveFileName('...')).toBe('file');
  });
});
