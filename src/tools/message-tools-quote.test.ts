import { describe, it, expect, vi, beforeEach } from 'vitest';
import { sendMessage } from '../api/chatsvc-api.js';
import { prepareChatAttachments } from '../api/chat-attachments.js';
import { fetchQuoteReply, type QuoteReply } from '../api/chatsvc-quote-reply.js';
import type { ChatFileEntry } from '../types/teams.js';
import { ok, err } from '../types/result.js';
import { ErrorCode, createError } from '../types/errors.js';
import { sendMessageTool, SendMessageInputSchema } from './message-tools.js';

vi.mock('../api/chatsvc-api.js', () => ({ sendMessage: vi.fn() }));
vi.mock('../api/chat-attachments.js', async importOriginal => ({
  ...(await importOriginal<typeof import('../api/chat-attachments.js')>()),
  prepareChatAttachments: vi.fn(),
}));
vi.mock('../api/chatsvc-quote-reply.js', () => ({ fetchQuoteReply: vi.fn() }));

const CHAT = '19:abc@thread.v2';
const QUOTE: QuoteReply = {
  html: '<blockquote itemscope itemtype="http://schema.skype.com/Reply" itemid="1700000000000"></blockquote>',
  reference: { messageId: 1700000000000, sender: '8:orgid:ada', time: 1700000000000 },
};

function run(input: Record<string, unknown>) {
  return sendMessageTool.handler(SendMessageInputSchema.parse(input));
}

beforeEach(() => {
  vi.clearAllMocks();
  vi.mocked(fetchQuoteReply).mockResolvedValue(ok(QUOTE));
  vi.mocked(prepareChatAttachments).mockResolvedValue(ok({ files: [{ fileName: 'a.txt' } as unknown as ChatFileEntry], uploaded: [], warnings: [] }));
  vi.mocked(sendMessage).mockResolvedValue(ok({ messageId: '1', timestamp: 1700000005000 }));
});

describe('teams_send_message quoteMessageId', () => {
  it('reads the quoted message from the same conversation and sends its quote', async () => {
    const result = await run({ content: 'Done', conversationId: CHAT, quoteMessageId: '1700000000000' });

    expect(fetchQuoteReply).toHaveBeenCalledWith(CHAT, '1700000000000');
    expect(vi.mocked(sendMessage).mock.calls[0][2]).toMatchObject({ quote: QUOTE });
    expect(result).toMatchObject({ success: true, data: { quoteMessageId: '1700000000000', serverMessageId: '1700000005000' } });
  });

  it('uploads and sends nothing when the quoted message cannot be read', async () => {
    vi.mocked(fetchQuoteReply).mockResolvedValueOnce(err(createError(ErrorCode.NOT_FOUND, 'Could not read message 1 to quote it')));

    const result = await run({ content: 'Done', conversationId: CHAT, quoteMessageId: '1', attachments: [{ path: '/home/ada/a.txt' }] });

    expect(result).toMatchObject({ success: false, error: { code: ErrorCode.NOT_FOUND } });
    expect(prepareChatAttachments).not.toHaveBeenCalled();
    expect(sendMessage).not.toHaveBeenCalled();
  });

  it('sends no quote without quoteMessageId', async () => {
    await run({ content: 'Done', conversationId: CHAT });

    expect(fetchQuoteReply).not.toHaveBeenCalled();
    expect(vi.mocked(sendMessage).mock.calls[0][2]?.quote).toBeUndefined();
  });
});
