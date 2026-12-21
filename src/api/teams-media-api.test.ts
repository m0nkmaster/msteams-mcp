import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import { mkdtemp, readFile, readdir, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createHash } from 'node:crypto';
import { requireMessageAuth } from '../utils/auth-guards.js';
import { ok, err } from '../types/result.js';
import { ErrorCode, createError } from '../types/errors.js';
import { downloadPicture } from './teams-media-api.js';

vi.mock('../utils/auth-guards.js', () => ({ requireMessageAuth: vi.fn(), requireGraphTokenAsync: vi.fn() }));

const URL_FULL = 'https://us-api.asm.skype.com/v1/objects/0-eus-d1-0123456789abcdef/views/imgpsh_fullsize';
const BYTES = Buffer.from('\u0089PNG pretend picture');
const fetchMock = vi.fn();
let dir: string;

beforeEach(async () => {
  vi.clearAllMocks();
  vi.mocked(requireMessageAuth).mockReturnValue(ok({ skypeToken: 'skype', authToken: 'a', userMri: '8:orgid:self' }));
  fetchMock.mockImplementation(async () => new Response(BYTES, { status: 200, headers: { 'content-type': 'image/png' } }));
  vi.stubGlobal('fetch', fetchMock);
  dir = await mkdtemp(join(tmpdir(), 'teams-media-'));
});

afterEach(async () => {
  vi.unstubAllGlobals();
  await rm(dir, { recursive: true, force: true });
});

describe('downloadPicture', () => {
  it('saves the picture, sending the skype token without following redirects', async () => {
    const out = join(dir, 'shot.png');

    expect(await downloadPicture(URL_FULL, out)).toEqual(ok({
      outputPath: out, size: BYTES.length, contentType: 'image/png', sha256: createHash('sha256').update(BYTES).digest('hex'),
    }));

    expect(await readFile(out)).toEqual(BYTES);
    expect(fetchMock).toHaveBeenCalledWith(URL_FULL, expect.objectContaining({
      redirect: 'error', headers: { Authorization: 'skype_token skype' },
    }));
  });

  it.each([
    { status: 401, code: ErrorCode.AUTH_EXPIRED },
    { status: 403, code: ErrorCode.ACCESS_DENIED },
    { status: 404, code: ErrorCode.NOT_FOUND },
    { status: 500, code: ErrorCode.API_ERROR },
  ])('reports HTTP $status as $code and leaves no file', async ({ status, code }) => {
    fetchMock.mockResolvedValue(new Response(null, { status }));
    expect(await downloadPicture(URL_FULL, join(dir, 'shot.png'))).toMatchObject({ ok: false, error: { code } });
    expect(await readdir(dir)).toEqual([]);
  });

  it.each([
    { name: 'a URL outside the media service', url: 'https://evil.example/v1/objects/0-eus-d1-01/views/imgo', path: '/tmp/never-written.png' },
    { name: 'a relative path', url: URL_FULL, path: 'shot.png' },
  ])('refuses $name before using the token', async ({ url, path }) => {
    expect(await downloadPicture(url, path)).toMatchObject({ ok: false, error: { code: ErrorCode.INVALID_INPUT } });
    expect(requireMessageAuth).not.toHaveBeenCalled();
    expect(fetchMock).not.toHaveBeenCalled();
  });

  it('passes on a missing login', async () => {
    vi.mocked(requireMessageAuth).mockReturnValue(err(createError(ErrorCode.AUTH_REQUIRED, 'missing')));
    expect(await downloadPicture(URL_FULL, join(dir, 'shot.png'))).toMatchObject({ ok: false, error: { code: ErrorCode.AUTH_REQUIRED } });
    expect(fetchMock).not.toHaveBeenCalled();
  });
});
