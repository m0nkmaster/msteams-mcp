import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import { mkdir, mkdtemp, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { httpRequest } from '../utils/http.js';
import { requireGraphTokenAsync, requireMessageAuthWithConfig } from '../utils/auth-guards.js';
import { ok, err } from '../types/result.js';
import { ErrorCode, createError } from '../types/errors.js';
import { MAX_MESSAGE_ATTACHMENTS, UPLOAD_ROOTS_ENV } from '../constants.js';
import { uploadChatFile, grantReadAccess, type UploadedDriveItem } from './graph-upload-api.js';
import {
  prepareChatAttachments,
  classifyAttachmentTarget,
  selectRecipients,
  buildChatFileEntry,
  withUploadedLocations,
} from './chat-attachments.js';

vi.mock('../utils/http.js', () => ({ httpRequest: vi.fn() }));
vi.mock('../utils/auth-guards.js', () => ({
  requireGraphTokenAsync: vi.fn(),
  requireMessageAuthWithConfig: vi.fn(),
}));
vi.mock('./graph-upload-api.js', () => ({ uploadChatFile: vi.fn(), grantReadAccess: vi.fn() }));

const SELF = 'aaaaaaaa-0000-0000-0000-000000000001';
const BOB = 'bbbbbbbb-0000-0000-0000-000000000002';
const CAROL = 'cccccccc-0000-0000-0000-000000000003';
const ONE_ON_ONE = `19:${SELF}_${BOB}@unq.gbl.spaces`;
const GROUP = '19:abc123@thread.v2';
const SITE_URL = 'https://contoso-my.sharepoint.com/personal/ada_contoso_com';

const mockHttp = vi.mocked(httpRequest);
const mockUpload = vi.mocked(uploadChatFile);
const mockGrant = vi.mocked(grantReadAccess);
let dir: string;
let fileA: string;
let fileB: string;

function driveItem(name: string, id = `item-${name}`): UploadedDriveItem {
  return {
    id, name, size: 5,
    webUrl: `${SITE_URL}/Documents/Microsoft%20Teams%20Chat%20Files/${encodeURIComponent(name)}`,
    uniqueId: '0d4b1c9e-1111-2222-3333-444455556666',
    sharepointIds: { listId: 'list-1', siteId: 'site-1', siteUrl: SITE_URL, webId: 'web-1' },
  };
}

function roster(members: string[], properties: Record<string, string> = { threadType: 'chat', productThreadType: 'Chat' }) {
  return ok({ status: 200, headers: new Headers(), data: { members: members.map(id => ({ id, role: 'Admin' })), properties } });
}

beforeEach(async () => {
  vi.clearAllMocks();
  delete process.env[UPLOAD_ROOTS_ENV];
  dir = await mkdtemp(join(tmpdir(), 'chat-attachments-'));
  fileA = join(dir, 'a.txt');
  fileB = join(dir, 'b.pdf');
  await writeFile(fileA, 'hello');
  await writeFile(fileB, 'world');
  vi.mocked(requireMessageAuthWithConfig).mockReturnValue(ok({
    auth: { skypeToken: 's', authToken: 'a', userMri: `8:orgid:${SELF}` },
    region: 'emea', baseUrl: 'https://teams.microsoft.com',
  }));
  vi.mocked(requireGraphTokenAsync).mockResolvedValue(ok('graph-token'));
  mockUpload.mockImplementation(async file => ok(driveItem(file.name)));
  mockGrant.mockImplementation(async (_id, objectIds) => ({ granted: objectIds, failed: [] }));
});

afterEach(async () => {
  delete process.env[UPLOAD_ROOTS_ENV];
  await rm(dir, { recursive: true, force: true });
});

describe('classifyAttachmentTarget', () => {
  it.each([
    ['48:notes', 'self'],
    [ONE_ON_ONE, 'oneOnOne'],
    [GROUP, 'chat'],
    ['19:meeting_xyz@thread.v2', 'chat'],
    ['19:chan@thread.tacv2', 'channel'],
    ['19:legacy@thread.skype', 'ambiguous'],
    ['48:saved', 'unsupported'],
    ['8:orgid:someone', 'unsupported'],
  ])('%s -> %s', (id, kind) => {
    expect(classifyAttachmentTarget(id).kind).toBe(kind);
  });
});

describe('selectRecipients', () => {
  it('excludes self (case-insensitively) and bots, dedupes, and sets aside non-orgid members', () => {
    expect(selectRecipients(
      [`8:orgid:${SELF.toUpperCase()}`, `8:orgid:${BOB}`, `8:orgid:${BOB}`, '8:live:someone', '28:bot-id'],
      `8:orgid:${SELF}`,
    )).toEqual({ objectIds: [BOB], skipped: ['8:live:someone'] });
  });
});

describe('buildChatFileEntry', () => {
  it('builds the Teams web properties.files entry with a people-scoped permission', () => {
    const entry = buildChatFileEntry(driveItem('Q3 Report.PDF'));
    expect(entry).toMatchObject({
      '@type': 'http://schema.skype.com/File',
      version: 2,
      id: '0d4b1c9e-1111-2222-3333-444455556666',
      itemid: '0d4b1c9e-1111-2222-3333-444455556666',
      fileName: 'Q3 Report.PDF',
      title: 'Q3 Report.PDF',
      fileType: 'pdf',
      type: 'pdf',
      state: 'active',
      baseUrl: `${SITE_URL}/`,
      objectUrl: `${SITE_URL}/Documents/Microsoft%20Teams%20Chat%20Files/Q3%20Report.PDF`,
      fileInfo: { itemId: null, fileUrl: `${SITE_URL}/Documents/Microsoft%20Teams%20Chat%20Files/Q3%20Report.PDF`, siteUrl: `${SITE_URL}/`, shareUrl: null, shareId: null },
      fileChicletState: { serviceName: 'p2p', state: 'active' },
      permissionScope: 'users',
      sharepointIds: { listId: 'list-1', listItemUniqueId: '0d4b1c9e-1111-2222-3333-444455556666', siteId: 'site-1', siteUrl: SITE_URL, webId: 'web-1' },
    });
    expect(entry.permissionScope).not.toBe('anonymous');
  });
});

describe('prepareChatAttachments', () => {
  it('uploads and shares with the other member of a 1:1 chat, without a roster call', async () => {
    const result = await prepareChatAttachments(ONE_ON_ONE, [{ path: fileA }]);

    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(mockHttp).not.toHaveBeenCalled();
    expect(mockGrant).toHaveBeenCalledWith('item-a.txt', [BOB], 'graph-token');
    expect(result.value.uploaded).toEqual([{ path: fileA, name: 'a.txt', size: 5, webUrl: driveItem('a.txt').webUrl, sharedWith: 1 }]);
    expect(result.value.files).toHaveLength(1);
    expect(result.value.warnings).toEqual([]);
  });

  it('shares group-chat files with every orgid member from the roster except self', async () => {
    mockHttp.mockResolvedValueOnce(roster([`8:orgid:${SELF}`, `8:orgid:${BOB}`, `8:orgid:${CAROL}`]));

    const result = await prepareChatAttachments(GROUP, [{ path: fileA }, { path: fileB }]);

    expect(result.ok).toBe(true);
    expect(mockHttp.mock.calls[0][0]).toBe(`https://teams.microsoft.com/api/chatsvc/emea/v1/threads/${encodeURIComponent(GROUP)}?view=msnp24Equivalent`);
    expect(mockGrant).toHaveBeenCalledTimes(2);
    expect(mockGrant).toHaveBeenNthCalledWith(1, 'item-a.txt', [BOB, CAROL], 'graph-token');
  });

  it('warns about members it cannot share with instead of succeeding silently', async () => {
    mockHttp.mockResolvedValueOnce(roster([`8:orgid:${SELF}`, `8:orgid:${BOB}`, '8:teamsvisitor:guest1']));

    const result = await prepareChatAttachments(GROUP, [{ path: fileA }]);

    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.warnings).toEqual([expect.stringContaining('8:teamsvisitor:guest1')]);
    expect(result.value.uploaded[0].sharedWith).toBe(1);
  });

  it('reports grants Graph refused', async () => {
    mockHttp.mockResolvedValueOnce(roster([`8:orgid:${SELF}`, `8:orgid:${BOB}`, `8:orgid:${CAROL}`]));
    mockGrant.mockResolvedValueOnce({ granted: [BOB], failed: [{ objectId: CAROL, error: createError(ErrorCode.INVALID_INPUT, 'Granting access failed: user not found') }] });

    const result = await prepareChatAttachments(GROUP, [{ path: fileA }]);

    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.warnings[0]).toContain(CAROL);
    expect(result.value.warnings[0]).toContain('user not found');
    expect(result.value.uploaded[0].sharedWith).toBe(1);
  });

  it.each([
    [ErrorCode.API_ERROR, 'HTTP 500'],
    [ErrorCode.AUTH_EXPIRED, 'HTTP 401'],
  ])('fails with the roster error (%s) before uploading anything', async (code, message) => {
    mockHttp.mockResolvedValueOnce(err(createError(code, message)));
    const result = await prepareChatAttachments(GROUP, [{ path: fileA }]);
    // Nothing is uploaded yet, so an auth error may surface as-is (auto-login re-runs safely).
    expect(result).toMatchObject({ ok: false, error: { code } });
    expect(mockUpload).not.toHaveBeenCalled();
  });

  it('rejects a malformed roster before uploading or sharing', async () => {
    mockHttp.mockResolvedValueOnce(ok({ status: 200, headers: new Headers(), data: { members: [null] } }));
    const result = await prepareChatAttachments(GROUP, [{ path: fileA }]);
    expect(result).toMatchObject({ ok: false, error: { code: ErrorCode.API_ERROR } });
    expect(mockUpload).not.toHaveBeenCalled();
    expect(mockGrant).not.toHaveBeenCalled();
  });

  it('does not warn about bots', async () => {
    mockHttp.mockResolvedValueOnce(roster([`8:orgid:${SELF}`, `8:orgid:${BOB}`, '28:some-bot']));
    const result = await prepareChatAttachments(GROUP, [{ path: fileA }]);
    expect(result.ok && result.value.warnings).toEqual([]);
  });

  it('does not share self-notes', async () => {
    const result = await prepareChatAttachments('48:notes', [{ path: fileA }]);
    expect(result.ok).toBe(true);
    expect(mockHttp).not.toHaveBeenCalled();
    expect(mockGrant).not.toHaveBeenCalled();
  });

  describe('rejections before any upload', () => {
    async function expectRejected(conversationId: string, paths: string[], message: RegExp) {
      const result = await prepareChatAttachments(conversationId, paths.map(path => ({ path })));
      expect(result.ok).toBe(false);
      if (!result.ok) {
        expect(result.error.code).toBe(ErrorCode.INVALID_INPUT);
        expect(result.error.message).toMatch(message);
      }
      expect(mockUpload).not.toHaveBeenCalled();
    }

    it('rejects a channel ID', async () => {
      await expectRejected('19:chan@thread.tacv2', [fileA], /not supported in channels/);
    });

    it('rejects a legacy @thread.skype ID whose roster says it is a channel', async () => {
      mockHttp.mockResolvedValueOnce(roster([], { threadType: 'topic', productThreadType: 'TeamsStandardChannel' }));
      await expectRejected('19:legacy@thread.skype', [fileA], /not supported in channels/);
    });

    it('rejects other virtual conversations', async () => {
      await expectRejected('48:saved', [fileA], /only supported in 1:1 chats/);
    });

    it('rejects too many attachments', async () => {
      await expectRejected('48:notes', Array(MAX_MESSAGE_ATTACHMENTS + 1).fill(fileA), /At most/);
    });

    it('validates every file before uploading the first', async () => {
      await expectRejected('48:notes', [fileA, join(dir, 'missing.txt')], /Cannot access/);
    });

    it('refuses hidden paths when TEAMS_UPLOAD_ROOTS is unset', async () => {
      await mkdir(join(dir, '.ssh'));
      await writeFile(join(dir, '.ssh', 'id_ed25519'), 'key');
      await expectRejected('48:notes', [join(dir, '.ssh', 'id_ed25519')], /hidden file or directory/);
    });

    it('enforces TEAMS_UPLOAD_ROOTS', async () => {
      const allowed = join(dir, 'allowed');
      await mkdir(allowed);
      process.env[UPLOAD_ROOTS_ENV] = allowed;
      await expectRejected('48:notes', [fileA], /outside the directories allowed/);
    });
  });

  it('passes the optional Graph token failure through without uploading', async () => {
    vi.mocked(requireGraphTokenAsync).mockResolvedValueOnce(err(createError(ErrorCode.ACCESS_DENIED, 'no graph')));
    const result = await prepareChatAttachments('48:notes', [{ path: fileA }]);
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error.code).toBe(ErrorCode.ACCESS_DENIED);
    expect(mockUpload).not.toHaveBeenCalled();
  });

  it('lists already-uploaded files when a later upload fails', async () => {
    mockUpload
      .mockResolvedValueOnce(ok(driveItem('a.txt')))
      .mockResolvedValueOnce(err(createError(ErrorCode.API_ERROR, 'Uploading b.pdf failed: HTTP 507')));

    const result = await prepareChatAttachments('48:notes', [{ path: fileA }, { path: fileB }]);

    expect(result.ok).toBe(false);
    if (result.ok) return;
    expect(result.error.code).toBe(ErrorCode.API_ERROR);
    expect(result.error.message).toContain(`a.txt: ${driveItem('a.txt').webUrl}`);
  });
});

describe('withUploadedLocations', () => {
  const uploaded = [{ path: '/a', name: 'a.txt', size: 1, webUrl: 'https://x.sharepoint.com/a.txt', sharedWith: 0 }];

  it('leaves the error unchanged when nothing was uploaded', () => {
    const error = createError(ErrorCode.AUTH_EXPIRED, 'boom');
    expect(withUploadedLocations(error, [], 'x')).toBe(error);
  });

  it('never returns an auth code once files are uploaded', () => {
    const mapped = withUploadedLocations(createError(ErrorCode.AUTH_REQUIRED, 'HTTP 403'), uploaded, 'Not sent.');
    expect(mapped.code).toBe(ErrorCode.API_ERROR);
    expect(mapped.message).toContain('https://x.sharepoint.com/a.txt');
  });

  it('marks a retryable error not retryable once files are uploaded', () => {
    const mapped = withUploadedLocations(createError(ErrorCode.RATE_LIMITED, 'HTTP 429', { retryable: true }), uploaded, 'Not sent.');
    expect(mapped.code).toBe(ErrorCode.RATE_LIMITED);
    expect(mapped.retryable).toBe(false);
  });
});
