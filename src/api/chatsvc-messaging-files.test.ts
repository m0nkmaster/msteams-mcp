import { describe, it, expect, vi, beforeEach } from 'vitest';
import { httpRequest } from '../utils/http.js';
import { requireMessageAuthWithConfig } from '../utils/auth-guards.js';
import { ok } from '../types/result.js';
import { ErrorCode } from '../types/errors.js';
import { sendMessage, getMessage, getThreadMessages } from './chatsvc-messaging.js';
import type { ChatFileEntry } from '../types/teams.js';

vi.mock('../utils/http.js', () => ({ httpRequest: vi.fn() }));
vi.mock('../utils/auth-guards.js', () => ({
  requireMessageAuthWithConfig: vi.fn(),
  requireMessageAuth: vi.fn(),
  getTeamsBaseUrl: vi.fn(),
  getTenantId: vi.fn(),
}));
vi.mock('../auth/token-extractor.js', () => ({ getUserDisplayName: () => 'Ada' }));

const mockHttp = vi.mocked(httpRequest);
const FILE = { '@type': 'http://schema.skype.com/File', fileName: 'a.txt' } as unknown as ChatFileEntry;

beforeEach(() => {
  vi.clearAllMocks();
  vi.mocked(requireMessageAuthWithConfig).mockReturnValue(ok({
    auth: { skypeToken: 's', authToken: 'a', userMri: '8:orgid:self' },
    region: 'emea', baseUrl: 'https://teams.microsoft.com',
  }));
  mockHttp.mockResolvedValue(ok({ status: 201, headers: new Headers(), data: { OriginalArrivalTime: 1700000000000 } }));
});

describe('sendMessage with files', () => {
  it('sends properties.files as a JSON-encoded string', async () => {
    const result = await sendMessage('48:notes', 'see attached', { files: [FILE] });

    expect(result.ok).toBe(true);
    const body = JSON.parse((mockHttp.mock.calls[0][1] as { body: string }).body);
    expect(typeof body.properties.files).toBe('string');
    expect(JSON.parse(body.properties.files)).toEqual([FILE]);
  });

  it('omits properties when there are no files', async () => {
    await sendMessage('48:notes', 'plain', { files: [] });
    const body = JSON.parse((mockHttp.mock.calls[0][1] as { body: string }).body);
    expect(body.properties).toBeUndefined();
  });

  it('refuses files on a scheduled message', async () => {
    const result = await sendMessage('48:notes', 'later', { files: [FILE], scheduleAt: '2099-01-01T09:00:00Z' });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error.code).toBe(ErrorCode.INVALID_INPUT);
    expect(mockHttp).not.toHaveBeenCalled();
  });
});

describe('reading messages with files and images', () => {
  const RAW = {
    id: '1700000000001',
    messagetype: 'RichText/Html',
    content: '<p><img itemtype="http://schema.skype.com/AMSImage" src="https://us-api.asm.skype.com/v1/objects/0-eus-d1-abc/views/imgo" alt="image"></p>',
    from: '8:orgid:ana',
    imdisplayname: 'Ana',
    originalarrivaltime: '2026-06-30T10:00:00Z',
    properties: { files: JSON.stringify([{ ...FILE, fileType: 'txt', objectUrl: 'https://contoso-my.sharepoint.com/personal/ana/Documents/a.txt' }]) },
  };
  const EXPECTED_FILES = [{ name: 'a.txt', type: 'txt', url: 'https://contoso-my.sharepoint.com/personal/ana/Documents/a.txt' }];

  it('getThreadMessages returns the image as text and the files', async () => {
    mockHttp.mockResolvedValue(ok({ status: 200, headers: new Headers(), data: { messages: [RAW] } }));
    const result = await getThreadMessages('19:chat@thread.v2');
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.messages[0].content).toBe('[image]');
    expect(result.value.messages[0].files).toEqual(EXPECTED_FILES);
  });

  it('getMessage returns the files', async () => {
    mockHttp.mockResolvedValue(ok({ status: 200, headers: new Headers(), data: RAW }));
    const result = await getMessage('19:chat@thread.v2', '1700000000001');
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.files).toEqual(EXPECTED_FILES);
  });

  it('leaves files out when the message has none', async () => {
    mockHttp.mockResolvedValue(ok({ status: 200, headers: new Headers(), data: { ...RAW, properties: {} } }));
    const result = await getMessage('19:chat@thread.v2', '1700000000001');
    expect(result.ok && result.value.files).toBeUndefined();
  });
});
