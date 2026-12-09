import { describe, it, expect, vi, beforeEach } from 'vitest';
import { httpRequest } from '../utils/http.js';
import { invalidateAccessToken } from '../auth/token-extractor.js';
import { ok, err } from '../types/result.js';
import { ErrorCode, createError } from '../types/errors.js';
import type { LocalUploadFile } from '../utils/local-files.js';
import {
  GRAPH_SIMPLE_UPLOAD_MAX_BYTES,
  GRAPH_UPLOAD_CHUNK_BYTES,
  GRAPH_UPLOAD_CHUNK_UNIT_BYTES,
  GRAPH_INVITE_BATCH_SIZE,
} from '../constants.js';
import { uploadChatFile, grantReadAccess, uniqueIdFromETag } from './graph-upload-api.js';

vi.mock('../utils/http.js', () => ({ httpRequest: vi.fn() }));
vi.mock('../utils/auth-guards.js', () => ({ requireGraphTokenAsync: vi.fn() }));
vi.mock('../auth/token-extractor.js', () => ({ invalidateAccessToken: vi.fn() }));

const mockHttp = vi.mocked(httpRequest);
const UPLOAD_URL = 'https://contoso-my.sharepoint.com/personal/ada_contoso_com/_api/v2.0/drive/items/x/uploadSession?guid=1&tempauth=secret';
const SITE_URL = 'https://contoso-my.sharepoint.com/personal/ada_contoso_com';

function memoryFile(bytes: Buffer, name = 'report.pdf'): LocalUploadFile {
  return {
    path: `/home/ada/${name}`,
    name,
    size: bytes.length,
    read: async (position, length) => bytes.subarray(position, position + length),
    close: async () => {},
  };
}

function response<T>(data: T, status = 200) {
  return ok({ status, headers: new Headers(), data });
}

function itemDetails(overrides: Record<string, unknown> = {}) {
  return response({
    id: '01ITEM', name: 'report 1.pdf', size: 9,
    webUrl: `${SITE_URL}/Documents/Microsoft%20Teams%20Chat%20Files/report%201.pdf`,
    eTag: '"{0D4B1C9E-1111-2222-3333-444455556666},1"',
    sharepointIds: { listId: 'list-1', listItemUniqueId: '0D4B1C9E-1111-2222-3333-444455556666', siteId: 'site-1', siteUrl: SITE_URL, webId: 'web-1' },
    ...overrides,
  });
}

type CallOptions = { method?: string; headers?: Record<string, string>; body?: unknown; maxRetries?: number; redirect?: string };
const call = (i: number) => ({ url: mockHttp.mock.calls[i][0] as string, opts: mockHttp.mock.calls[i][1] as CallOptions });

beforeEach(() => {
  vi.clearAllMocks();
});

describe('uploadChatFile: simple upload', () => {
  it('PUTs a small file into the Teams chat folder with rename-on-conflict, then reads back SharePoint IDs', async () => {
    mockHttp.mockResolvedValueOnce(response({ id: '01ITEM', name: 'report 1.pdf' }, 201)).mockResolvedValueOnce(itemDetails());
    const bytes = Buffer.from('pdf bytes');

    const result = await uploadChatFile(memoryFile(bytes), 'graph-token');

    expect(result).toEqual(ok({
      id: '01ITEM', name: 'report 1.pdf', size: 9,
      webUrl: `${SITE_URL}/Documents/Microsoft%20Teams%20Chat%20Files/report%201.pdf`,
      uniqueId: '0d4b1c9e-1111-2222-3333-444455556666',
      sharepointIds: { listId: 'list-1', siteId: 'site-1', siteUrl: SITE_URL, webId: 'web-1' },
    }));

    const put = call(0);
    const url = new URL(put.url);
    expect(url.origin).toBe('https://graph.microsoft.com');
    expect(decodeURIComponent(url.pathname)).toBe('/v1.0/me/drive/root:/Microsoft Teams Chat Files/report.pdf:/content');
    expect(url.searchParams.get('@microsoft.graph.conflictBehavior')).toBe('rename');
    expect(put.opts).toMatchObject({ method: 'PUT', maxRetries: 1 });
    expect(put.opts.headers?.Authorization).toBe('Bearer graph-token');
    expect(Buffer.from(put.opts.body as Uint8Array)).toEqual(bytes);

    const get = new URL(call(1).url);
    expect(get.pathname).toBe('/v1.0/me/drive/items/01ITEM');
    expect(get.searchParams.get('$select')!.split(',')).toEqual(expect.arrayContaining(['sharepointIds', 'webUrl', 'eTag', 'size']));
  });

  it('falls back to the eTag GUID when sharepointIds has no listItemUniqueId', async () => {
    mockHttp.mockResolvedValueOnce(response({ id: '01ITEM' }))
      .mockResolvedValueOnce(itemDetails({ sharepointIds: { siteUrl: SITE_URL } }));
    const result = await uploadChatFile(memoryFile(Buffer.from('x')), 't');
    expect(result.ok && result.value.uniqueId).toBe('0d4b1c9e-1111-2222-3333-444455556666');
  });

  it('deletes the upload again when its SharePoint details cannot be read back', async () => {
    mockHttp
      .mockResolvedValueOnce(response({ id: '01ITEM', webUrl: `${SITE_URL}/Documents/x` }))
      .mockResolvedValueOnce(itemDetails({ sharepointIds: undefined }))
      .mockResolvedValueOnce(response({}, 204));
    const result = await uploadChatFile(memoryFile(Buffer.from('x')), 't');
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error.message).toContain('was deleted again');
    expect(call(2)).toMatchObject({ url: 'https://graph.microsoft.com/v1.0/me/drive/items/01ITEM', opts: { method: 'DELETE' } });
  });

  it('names the stored file when the read-back fails and it cannot be deleted', async () => {
    mockHttp
      .mockResolvedValueOnce(response({ id: '01ITEM', webUrl: `${SITE_URL}/Documents/x` }))
      .mockResolvedValueOnce(err(createError(ErrorCode.API_ERROR, 'HTTP 503')))
      .mockResolvedValueOnce(err(createError(ErrorCode.API_ERROR, 'HTTP 503')));
    const result = await uploadChatFile(memoryFile(Buffer.from('x')), 't');
    expect(result.ok).toBe(false);
    if (!result.ok) {
      expect(result.error.message).toContain(`remains at ${SITE_URL}/Documents/x`);
      expect([ErrorCode.AUTH_EXPIRED, ErrorCode.AUTH_REQUIRED]).not.toContain(result.error.code);
    }
  });

  it('maps a rejected Graph token to a retryable API_ERROR, never AUTH_EXPIRED', async () => {
    mockHttp.mockResolvedValueOnce(err(createError(ErrorCode.AUTH_EXPIRED, 'HTTP 401')));
    const result = await uploadChatFile(memoryFile(Buffer.from('x')), 'stale');
    expect(result.ok).toBe(false);
    if (!result.ok) {
      expect(result.error.code).toBe(ErrorCode.API_ERROR);
      expect(result.error.retryable).toBe(true);
    }
    expect(invalidateAccessToken).toHaveBeenCalledWith('stale');
  });
});

describe('uploadChatFile: upload session', () => {
  const size = 2 * GRAPH_UPLOAD_CHUNK_BYTES + 1234;
  const bytes = Buffer.alloc(size, 7);

  it('uses chunks that are multiples of 320 KiB', () => {
    expect(GRAPH_UPLOAD_CHUNK_BYTES % GRAPH_UPLOAD_CHUNK_UNIT_BYTES).toBe(0);
    expect(GRAPH_SIMPLE_UPLOAD_MAX_BYTES).toBeLessThan(size);
  });

  it('creates a rename-on-conflict session and PUTs consecutive Content-Range chunks without a token', async () => {
    mockHttp
      .mockResolvedValueOnce(response({ uploadUrl: UPLOAD_URL }))
      .mockResolvedValueOnce(response({ nextExpectedRanges: [`${GRAPH_UPLOAD_CHUNK_BYTES}-`] }, 202))
      .mockResolvedValueOnce(response({ nextExpectedRanges: [`${2 * GRAPH_UPLOAD_CHUNK_BYTES}-`] }, 202))
      .mockResolvedValueOnce(response({ id: '01BIG', name: 'video.mp4' }, 201))
      .mockResolvedValueOnce(itemDetails({ id: '01BIG', name: 'video.mp4', size }));

    const result = await uploadChatFile(memoryFile(bytes, 'video.mp4'), 'graph-token');
    expect(result.ok).toBe(true);

    const create = call(0);
    expect(decodeURIComponent(new URL(create.url).pathname)).toBe('/v1.0/me/drive/root:/Microsoft Teams Chat Files/video.mp4:/createUploadSession');
    expect(JSON.parse(create.opts.body as string)).toEqual({ item: { '@microsoft.graph.conflictBehavior': 'rename', name: 'video.mp4' } });

    const chunks = [1, 2, 3].map(call);
    expect(chunks.map(c => c.opts.headers?.['Content-Range'])).toEqual([
      `bytes 0-${GRAPH_UPLOAD_CHUNK_BYTES - 1}/${size}`,
      `bytes ${GRAPH_UPLOAD_CHUNK_BYTES}-${2 * GRAPH_UPLOAD_CHUNK_BYTES - 1}/${size}`,
      `bytes ${2 * GRAPH_UPLOAD_CHUNK_BYTES}-${size - 1}/${size}`,
    ]);
    expect(chunks.map(c => (c.opts.body as Uint8Array).length)).toEqual([GRAPH_UPLOAD_CHUNK_BYTES, GRAPH_UPLOAD_CHUNK_BYTES, 1234]);
    for (const chunk of chunks) {
      expect(chunk.url).toBe(UPLOAD_URL);
      expect(chunk.opts).toMatchObject({ method: 'PUT', redirect: 'error' });
      expect(chunk.opts.headers?.Authorization).toBeUndefined();
    }
    expect(new URL(call(4).url).pathname).toBe('/v1.0/me/drive/items/01BIG');
  });

  it('refuses an upload URL that is not on SharePoint', async () => {
    mockHttp.mockResolvedValueOnce(response({ uploadUrl: 'https://evil.example.com/upload' }));
    const result = await uploadChatFile(memoryFile(bytes, 'video.mp4'), 't');
    expect(result.ok).toBe(false);
    expect(mockHttp).toHaveBeenCalledTimes(1);
  });

  it('handles a file that is an exact multiple of the chunk size', async () => {
    const exact = Buffer.alloc(2 * GRAPH_UPLOAD_CHUNK_BYTES, 1);
    mockHttp
      .mockResolvedValueOnce(response({ uploadUrl: UPLOAD_URL }))
      .mockResolvedValueOnce(response({ nextExpectedRanges: [`${GRAPH_UPLOAD_CHUNK_BYTES}-`] }, 202))
      .mockResolvedValueOnce(response({ id: '01BIG' }, 201))
      .mockResolvedValueOnce(itemDetails({ id: '01BIG' }));
    const result = await uploadChatFile(memoryFile(exact, 'exact.bin'), 't');
    expect(result.ok).toBe(true);
    expect([1, 2].map(i => call(i).opts.headers?.['Content-Range'])).toEqual([
      `bytes 0-${GRAPH_UPLOAD_CHUNK_BYTES - 1}/${exact.length}`,
      `bytes ${GRAPH_UPLOAD_CHUNK_BYTES}-${exact.length - 1}/${exact.length}`,
    ]);
    expect(mockHttp).toHaveBeenCalledTimes(4);
  });

  it('does not retry chunks: a stored range cannot be re-sent', async () => {
    mockHttp
      .mockResolvedValueOnce(response({ uploadUrl: UPLOAD_URL }))
      .mockResolvedValueOnce(response({}, 202))
      .mockResolvedValueOnce(response({}, 202))
      .mockResolvedValueOnce(response({ id: '01BIG' }, 201))
      .mockResolvedValueOnce(itemDetails({ id: '01BIG' }));
    await uploadChatFile(memoryFile(bytes, 'video.mp4'), 't');
    for (const i of [1, 2, 3]) expect(call(i).opts.maxRetries).toBe(1);
  });

  it.each([
    [ErrorCode.AUTH_EXPIRED, 'HTTP 401', ErrorCode.API_ERROR],
    [ErrorCode.ACCESS_DENIED, 'HTTP 403', ErrorCode.ACCESS_DENIED],
  ])('reports a %s from the upload URL without an auth code', async (code, message, expected) => {
    mockHttp
      .mockResolvedValueOnce(response({ uploadUrl: UPLOAD_URL }))
      .mockResolvedValueOnce(err(createError(code, message)))
      .mockResolvedValueOnce(response({}, 204));
    const result = await uploadChatFile(memoryFile(bytes, 'video.mp4'), 'graph-token');
    expect(result.ok).toBe(false);
    if (!result.ok) {
      expect(result.error.code).toBe(expected);
      expect(result.error.retryable).toBe(false);
    }
    // The pre-authenticated URL's refusal says nothing about the Graph token.
    expect(invalidateAccessToken).not.toHaveBeenCalled();
  });

  it('does not cancel the session when the last chunk fails, and says the file may exist', async () => {
    mockHttp
      .mockResolvedValueOnce(response({ uploadUrl: UPLOAD_URL }))
      .mockResolvedValueOnce(response({}, 202))
      .mockResolvedValueOnce(response({}, 202))
      .mockResolvedValueOnce(err(createError(ErrorCode.TIMEOUT, 'Request timed out')));
    const result = await uploadChatFile(memoryFile(bytes, 'video.mp4'), 't');
    expect(result.ok).toBe(false);
    if (!result.ok) {
      expect(result.error.message).toContain('may still have completed');
      expect(result.error.retryable).toBe(false);
    }
    expect(mockHttp).toHaveBeenCalledTimes(4);
  });

  it('cancels the session when a chunk fails', async () => {
    mockHttp
      .mockResolvedValueOnce(response({ uploadUrl: UPLOAD_URL }))
      .mockResolvedValueOnce(err(createError(ErrorCode.API_ERROR, 'HTTP 503')))
      .mockResolvedValueOnce(response({}, 204));
    const result = await uploadChatFile(memoryFile(bytes, 'video.mp4'), 't');
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error.message).toContain('failed at byte 0');
    expect(call(2)).toMatchObject({ url: UPLOAD_URL, opts: { method: 'DELETE' } });
  });
});

describe('grantReadAccess', () => {
  it('invites by object ID with sign-in required, no email, read role', async () => {
    mockHttp.mockResolvedValue(response({ value: [] }));
    const result = await grantReadAccess('01ITEM', ['a', 'b'], 'graph-token');

    expect(result).toEqual({ granted: ['a', 'b'], failed: [] });
    const invite = call(0);
    expect(invite.url).toBe('https://graph.microsoft.com/v1.0/me/drive/items/01ITEM/invite');
    expect(JSON.parse(invite.opts.body as string)).toEqual({
      recipients: [{ objectId: 'a' }, { objectId: 'b' }],
      requireSignIn: true,
      sendInvitation: false,
      roles: ['read'],
    });
  });

  it('retries a refused batch one by one to name the members that failed', async () => {
    mockHttp
      .mockResolvedValueOnce(err(createError(ErrorCode.INVALID_INPUT, 'HTTP 400: invalidRequest')))
      .mockResolvedValueOnce(response({ value: [] }))
      .mockResolvedValueOnce(err(createError(ErrorCode.INVALID_INPUT, 'HTTP 400: user not found')));
    const result = await grantReadAccess('01ITEM', ['a', 'b'], 't');
    expect(result.granted).toEqual(['a']);
    expect(result.failed).toHaveLength(1);
    expect(result.failed[0]).toMatchObject({ objectId: 'b', error: { message: expect.stringContaining('user not found') } });
  });

  it.each([
    ['policy refusal (403)', createError(ErrorCode.ACCESS_DENIED, 'HTTP 403: sharing disabled')],
    ['rejected token (401)', createError(ErrorCode.AUTH_EXPIRED, 'HTTP 401')],
    ['throttling', createError(ErrorCode.RATE_LIMITED, 'HTTP 429')],
    ['outage', createError(ErrorCode.API_ERROR, 'HTTP 503')],
  ])('stops at a systemic %s and marks everyone left as failed', async (_label, error) => {
    mockHttp.mockResolvedValueOnce(err(error));
    const ids = Array.from({ length: GRAPH_INVITE_BATCH_SIZE + 2 }, (_, i) => `id-${i}`);
    const result = await grantReadAccess('01ITEM', ids, 't');
    expect(result.granted).toEqual([]);
    expect(result.failed.map(f => f.objectId)).toEqual(ids);
    expect(mockHttp).toHaveBeenCalledTimes(1);
  });

  it('stops one-by-one retries at a systemic error', async () => {
    mockHttp
      .mockResolvedValueOnce(err(createError(ErrorCode.INVALID_INPUT, 'HTTP 400')))
      .mockResolvedValueOnce(response({ value: [] }))
      .mockResolvedValueOnce(err(createError(ErrorCode.API_ERROR, 'HTTP 503')));
    const result = await grantReadAccess('01ITEM', ['a', 'b', 'c'], 't');
    expect(result.granted).toEqual(['a']);
    expect(result.failed.map(f => f.objectId)).toEqual(['b', 'c']);
    expect(mockHttp).toHaveBeenCalledTimes(3);
  });

  it('splits large rosters into batches', async () => {
    mockHttp.mockResolvedValue(response({ value: [] }));
    const ids = Array.from({ length: GRAPH_INVITE_BATCH_SIZE + 1 }, (_, i) => `id-${i}`);
    const result = await grantReadAccess('01ITEM', ids, 't');
    expect(result.granted).toHaveLength(ids.length);
    expect(mockHttp).toHaveBeenCalledTimes(2);
  });
});

describe('uniqueIdFromETag', () => {
  it('extracts the lowercase GUID', () => {
    expect(uniqueIdFromETag('"{0D4B1C9E-1111-2222-3333-444455556666},3"')).toBe('0d4b1c9e-1111-2222-3333-444455556666');
    expect(uniqueIdFromETag('"c:{x},1"')).toBeUndefined();
    expect(uniqueIdFromETag(undefined)).toBeUndefined();
  });
});
