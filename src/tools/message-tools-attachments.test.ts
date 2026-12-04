import { describe, it, expect, vi, beforeEach } from 'vitest';
import { sendMessage } from '../api/chatsvc-api.js';
import { prepareChatAttachments, type UploadedAttachment } from '../api/chat-attachments.js';
import type { ChatFileEntry } from '../types/teams.js';
import { ok, err } from '../types/result.js';
import { ErrorCode, createError } from '../types/errors.js';
import { MAX_MESSAGE_ATTACHMENTS } from '../constants.js';
import { sendMessageTool, SendMessageInputSchema } from './message-tools.js';

vi.mock('../api/chatsvc-api.js', () => ({ sendMessage: vi.fn() }));
vi.mock('../api/chat-attachments.js', async importOriginal => ({
  ...(await importOriginal<typeof import('../api/chat-attachments.js')>()),
  prepareChatAttachments: vi.fn(),
}));

const CHAT = '19:abc@thread.v2';
const UPLOADED: UploadedAttachment = {
  path: '/home/ada/a.txt', name: 'a.txt', size: 5,
  webUrl: 'https://contoso-my.sharepoint.com/personal/ada/Documents/Microsoft%20Teams%20Chat%20Files/a.txt', sharedWith: 2,
};
const FILE = { fileName: 'a.txt' } as unknown as ChatFileEntry;

function run(input: Record<string, unknown>) {
  return sendMessageTool.handler(SendMessageInputSchema.parse(input));
}

beforeEach(() => {
  vi.clearAllMocks();
  vi.mocked(prepareChatAttachments).mockResolvedValue(ok({ files: [FILE], uploaded: [UPLOADED], warnings: [] }));
  vi.mocked(sendMessage).mockResolvedValue(ok({ messageId: '1', timestamp: 1700000000000 }));
});

describe('teams_send_message attachments', () => {
  it('validates the attachments array', () => {
    expect(SendMessageInputSchema.safeParse({ content: 'x', attachments: [] }).success).toBe(false);
    expect(SendMessageInputSchema.safeParse({ content: 'x', attachments: [{ path: '' }] }).success).toBe(false);
    expect(SendMessageInputSchema.safeParse({
      content: 'x', attachments: Array(MAX_MESSAGE_ATTACHMENTS + 1).fill({ path: '/a' }),
    }).success).toBe(false);
    expect(sendMessageTool.definition.inputSchema.properties).toHaveProperty('attachments');
  });

  it('uploads, then sends the files with the message and reports them', async () => {
    const result = await run({ content: 'see attached', conversationId: CHAT, attachments: [{ path: '/home/ada/a.txt' }] });

    expect(prepareChatAttachments).toHaveBeenCalledWith(CHAT, [{ path: '/home/ada/a.txt' }]);
    expect(vi.mocked(sendMessage).mock.calls[0][2]).toMatchObject({ files: [FILE] });
    expect(result).toMatchObject({ success: true, data: { attachments: [UPLOADED] } });
    expect(result.success && result.data.warnings).toBeUndefined();
  });

  it('surfaces partial-sharing warnings in a successful result', async () => {
    vi.mocked(prepareChatAttachments).mockResolvedValueOnce(ok({ files: [FILE], uploaded: [UPLOADED], warnings: ['not shared with 8:live:x'] }));
    const result = await run({ content: 'x', conversationId: CHAT, attachments: [{ path: '/home/ada/a.txt' }] });
    expect(result).toMatchObject({ success: true, data: { warnings: ['not shared with 8:live:x'] } });
  });

  it('rejects scheduleAt with attachments before uploading anything', async () => {
    const result = await run({ content: 'x', conversationId: CHAT, scheduleAt: '2099-01-01T09:00:00Z', attachments: [{ path: '/a' }] });
    expect(result).toMatchObject({ success: false, error: { code: ErrorCode.INVALID_INPUT } });
    expect(prepareChatAttachments).not.toHaveBeenCalled();
    expect(sendMessage).not.toHaveBeenCalled();
  });

  it('does not send when preparing the attachments fails', async () => {
    vi.mocked(prepareChatAttachments).mockResolvedValueOnce(err(createError(ErrorCode.INVALID_INPUT, 'channels unsupported')));
    const result = await run({ content: 'x', conversationId: '19:c@thread.tacv2', attachments: [{ path: '/a' }] });
    expect(result).toMatchObject({ success: false, error: { message: 'channels unsupported' } });
    expect(sendMessage).not.toHaveBeenCalled();
  });

  it('says where the uploaded files are when sending fails afterwards', async () => {
    vi.mocked(sendMessage).mockResolvedValueOnce(err(createError(ErrorCode.API_ERROR, 'HTTP 500: chatsvc down')));
    const result = await run({ content: 'x', conversationId: CHAT, attachments: [{ path: '/home/ada/a.txt' }] });
    expect(result.success).toBe(false);
    if (result.success) return;
    expect(result.error.code).toBe(ErrorCode.API_ERROR);
    expect(result.error.message).toContain('HTTP 500: chatsvc down');
    expect(result.error.message).toContain(UPLOADED.webUrl);
  });

  it.each([ErrorCode.AUTH_EXPIRED, ErrorCode.AUTH_REQUIRED])(
    'turns a %s from sending after uploads into a non-auth error, so auto-login cannot re-upload',
    async code => {
      vi.mocked(sendMessage).mockResolvedValueOnce(err(createError(code, 'HTTP 401')));
      const result = await run({ content: 'x', conversationId: CHAT, attachments: [{ path: '/home/ada/a.txt' }] });
      expect(result.success).toBe(false);
      if (result.success) return;
      expect(result.error.code).toBe(ErrorCode.API_ERROR);
      expect(result.error.retryable).toBe(false);
      expect(result.error.message).toContain(UPLOADED.webUrl);
      expect(result.error.suggestions.join(' ')).toMatch(/teams_login, then resend/);
    });

  it('keeps auth errors as they are when nothing was uploaded', async () => {
    await run({ content: 'hi' });
    vi.mocked(sendMessage).mockResolvedValueOnce(err(createError(ErrorCode.AUTH_EXPIRED, 'HTTP 401')));
    const result = await run({ content: 'hi' });
    expect(result).toMatchObject({ success: false, error: { code: ErrorCode.AUTH_EXPIRED } });
  });

  it('leaves messages without attachments untouched', async () => {
    await run({ content: 'hi' });
    expect(prepareChatAttachments).not.toHaveBeenCalled();
    expect(vi.mocked(sendMessage).mock.calls[0][2]).toMatchObject({ files: undefined });
  });
});
