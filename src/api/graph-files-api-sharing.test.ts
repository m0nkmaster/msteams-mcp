import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { httpRequest } from '../utils/http.js';
import { requireGraphTokenAsync } from '../utils/auth-guards.js';
import { ok, err } from '../types/result.js';
import { ErrorCode, createError } from '../types/errors.js';
import { downloadFile, isSharingLink } from './graph-files-api.js';

vi.mock('../utils/http.js', () => ({ httpRequest: vi.fn() }));
vi.mock('../utils/auth-guards.js', () => ({ requireGraphTokenAsync: vi.fn() }));
vi.mock('../auth/token-extractor.js', () => ({ invalidateAccessToken: vi.fn() }));

const DRIVE_ITEM = 'https://graph.microsoft.com/v1.0/drives/b!abc_DEF-123/items/01VO3D63DYJHLB2KJCVFD3YH77DMC5RIEJ';
const PATH = 'https://contoso-my.sharepoint.com/personal/ana_contoso_com/Documents/Microsoft Teams Chat Files/demo.mov';
const LINK = 'https://contoso-my.sharepoint.com/:v:/g/personal/ana_contoso_com/EaBcDeFgHiJ';
const VIEWER = 'https://contoso.sharepoint.com/sites/Team/_layouts/15/Doc.aspx?sourcedoc=%7B1%7D';
const DOWNLOAD_URL = 'https://contoso-my.sharepoint.com/personal/ana_contoso_com/_layouts/15/download.aspx?UniqueId=1&tempauth=secret';
const BYTES = Buffer.from('pretend video bytes');
const SHARE_URL_HINT = /shareUrl from teams_get_shared_files/;

const mockHttp = vi.mocked(httpRequest);
let dir: string;

beforeEach(async () => {
  vi.clearAllMocks();
  vi.mocked(requireGraphTokenAsync).mockResolvedValue(ok('graph-token'));
  vi.stubGlobal('fetch', vi.fn(async () => new Response(BYTES, { status: 200 })));
  dir = await mkdtemp(join(tmpdir(), 'graph-files-sharing-'));
});

afterEach(async () => {
  vi.unstubAllGlobals();
  await rm(dir, { recursive: true, force: true });
});

describe('isSharingLink', () => {
  it.each([
    { name: 'a OneDrive sharing link', url: LINK, expected: true },
    { name: 'a team site sharing link', url: 'https://contoso.sharepoint.com/:w:/r/sites/Team/Doc.docx', expected: true },
    { name: 'a file path', url: PATH, expected: false },
    { name: 'a viewer URL', url: VIEWER, expected: false },
    { name: 'a Graph drive-item URL', url: DRIVE_ITEM, expected: false },
    { name: 'a sharing-link path on another host', url: 'https://example.com/:v:/g/personal/x', expected: false },
  ])('$name: $expected', ({ url, expected }) => {
    expect(isSharingLink(url)).toBe(expected);
  });
});

describe('downloadFile with SharePoint and OneDrive links', () => {
  it.each([
    { name: 'a sharing link', url: LINK, prefer: 'redeemSharingLink' },
    { name: 'a file path', url: PATH, prefer: 'redeemSharingLink' },
    { name: 'a Graph drive-item URL', url: DRIVE_ITEM, prefer: undefined },
  ])('asks Graph to open $name like Teams does (Prefer: $prefer)', async ({ url, prefer }) => {
    mockHttp.mockResolvedValue(ok({ status: 200, headers: new Headers(), data: {
      name: 'demo.mov', size: BYTES.length, file: { mimeType: 'video/quicktime' }, '@microsoft.graph.downloadUrl': DOWNLOAD_URL,
    } }));

    expect(await downloadFile(url, join(dir, 'demo.mov'))).toMatchObject({ ok: true, value: { size: BYTES.length } });

    const headers = (mockHttp.mock.calls[0][1] as { headers: Record<string, string> }).headers;
    expect(headers.Prefer).toBe(prefer);
  });

  it.each([
    { name: 'a file path', url: PATH, hinted: true },
    { name: 'a sharing link', url: LINK, hinted: false },
    { name: 'a Graph drive-item URL', url: DRIVE_ITEM, hinted: false },
  ])('on a 403 for $name, suggests the shareUrl: $hinted', async ({ url, hinted }) => {
    mockHttp.mockResolvedValue(err(createError(ErrorCode.AUTH_REQUIRED, 'HTTP 403')));

    const result = await downloadFile(url, join(dir, 'demo.mov'));

    expect(result).toMatchObject({ ok: false, error: { code: ErrorCode.ACCESS_DENIED } });
    if (result.ok) return;
    expect(result.error.suggestions.some(s => SHARE_URL_HINT.test(s))).toBe(hinted);
  });
});
