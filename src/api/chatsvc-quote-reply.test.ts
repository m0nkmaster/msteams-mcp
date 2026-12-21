import { describe, it, expect, vi, beforeEach } from 'vitest';
import { httpRequest } from '../utils/http.js';
import { requireMessageAuthWithConfig } from '../utils/auth-guards.js';
import { ok, err } from '../types/result.js';
import { ErrorCode, createError } from '../types/errors.js';
import type { RawChatsvcMessage } from '../types/api-responses.js';
import { buildQuoteReply, withQuote, fetchQuoteReply, QUOTE_PREVIEW_MAX_CHARS, type QuoteReply } from './chatsvc-quote-reply.js';
import { sendMessage } from './chatsvc-messaging.js';

vi.mock('../utils/http.js', () => ({ httpRequest: vi.fn() }));
vi.mock('../utils/auth-guards.js', () => ({
  requireMessageAuthWithConfig: vi.fn(),
  requireMessageAuth: vi.fn(),
  getTeamsBaseUrl: vi.fn(),
  getTenantId: vi.fn(),
}));
vi.mock('../auth/token-extractor.js', () => ({ getUserDisplayName: () => 'Ada' }));

const mockHttp = vi.mocked(httpRequest);
const ID = '1700000000000';
const ADA = '8:orgid:00000000-0000-0000-0000-00000000000a';
const CONTACTS_URL = `https://teams.microsoft.com/api/chatsvc/emea/v1/users/ME/contacts/${ADA}`;
const LONG_TEXT = 'word '.repeat(60).trim();

function quoteHtml(sender: string, name: string, preview: string): string {
  return `<blockquote itemscope itemtype="http://schema.skype.com/Reply" itemid="${ID}">` +
    `<strong itemprop="mri" itemid="${sender}">${name}</strong>` +
    `<span itemprop="time" itemid="${ID}"></span>` +
    `<p itemprop="preview">${preview}</p></blockquote>`;
}

const QUOTE: QuoteReply = {
  html: quoteHtml(ADA, 'Ada Lovelace', 'Can you review the PR?'),
  reference: { messageId: Number(ID), sender: ADA, time: Number(ID) },
};

function httpOk(data: unknown) {
  return ok({ status: 200, headers: new Headers(), data });
}

beforeEach(() => {
  vi.clearAllMocks();
  vi.mocked(requireMessageAuthWithConfig).mockReturnValue(ok({
    auth: { skypeToken: 's', authToken: 'a', userMri: '8:orgid:self' },
    region: 'emea', baseUrl: 'https://teams.microsoft.com',
  }));
});

describe('buildQuoteReply', () => {
  type Case = {
    name: string;
    from: string;
    imdisplayname?: string;
    content: string;
    wantName: string;
    wantPreview: string;
  };

  it.each<Case>([
    { name: 'a sender given as a contacts URL', from: CONTACTS_URL, imdisplayname: 'Ada Lovelace', content: '<p>Can you review the PR?</p>', wantName: 'Ada Lovelace', wantPreview: 'Can you review the PR?' },
    { name: 'a bare sender MRI', from: ADA, imdisplayname: 'Ada Lovelace', content: '<p>Can you review the PR?</p>', wantName: 'Ada Lovelace', wantPreview: 'Can you review the PR?' },
    { name: 'paragraphs on one line', from: ADA, imdisplayname: 'Ada Lovelace', content: '<p>First line</p><p>second line</p>', wantName: 'Ada Lovelace', wantPreview: 'First line second line' },
    { name: 'the quoted message\'s own quote left out', from: ADA, imdisplayname: 'Ada Lovelace', content: `${quoteHtml('8:orgid:other', 'Bob', 'Older text')}<p>Done, merged it</p>`, wantName: 'Ada Lovelace', wantPreview: 'Done, merged it' },
    { name: 'a long text cut with an ellipsis', from: ADA, imdisplayname: 'Ada Lovelace', content: `<p>${LONG_TEXT}</p>`, wantName: 'Ada Lovelace', wantPreview: `${LONG_TEXT.slice(0, QUOTE_PREVIEW_MAX_CHARS - 1)}…` },
    { name: 'HTML characters escaped', from: ADA, imdisplayname: 'Ada & <Co>', content: '<p>1 &lt; 2 &amp; "x"</p>', wantName: 'Ada &amp; &lt;Co&gt;', wantPreview: '1 &lt; 2 &amp; &quot;x&quot;' },
    { name: 'no display name', from: ADA, content: '<p>Hi</p>', wantName: '', wantPreview: 'Hi' },
  ])('quotes $name', ({ from, imdisplayname, content, wantName, wantPreview }) => {
    const message: RawChatsvcMessage = { id: ID, messagetype: 'RichText/Html', from, imdisplayname, content };

    expect(buildQuoteReply(message)).toEqual({
      html: quoteHtml(ADA, wantName, wantPreview),
      reference: { messageId: Number(ID), sender: ADA, time: Number(ID) },
    });
  });

  it.each<{ name: string; message: RawChatsvcMessage }>([
    { name: 'a message without a sender', message: { id: ID, messagetype: 'RichText/Html', content: '<p>Hi</p>' } },
    { name: 'a message without a numeric ID', message: { id: 'abc', messagetype: 'Text', from: ADA, content: 'Hi' } },
    { name: 'a system event', message: { id: ID, messagetype: 'ThreadActivity/AddMember', from: ADA, content: '<addmember/>' } },
  ])('refuses $name', ({ message }) => {
    expect(buildQuoteReply(message)).toBeUndefined();
  });
});

describe('withQuote', () => {
  it.each<{ name: string; content: string; messagetype: string; wantReply: string }>([
    { name: 'HTML as it is', content: '<p><b>Done</b></p>', messagetype: 'RichText/Html', wantReply: '<p><b>Done</b></p>' },
    { name: 'plain text escaped, with its line breaks', content: 'a < b\nnext', messagetype: 'Text', wantReply: '<p>a &lt; b<br>next</p>' },
  ])('puts the quote before $name', ({ content, messagetype, wantReply }) => {
    expect(withQuote(QUOTE, content, messagetype)).toBe(QUOTE.html + wantReply);
  });
});

describe('fetchQuoteReply', () => {
  it('reads the message from the same conversation', async () => {
    mockHttp.mockResolvedValueOnce(httpOk({ id: ID, messagetype: 'RichText/Html', from: CONTACTS_URL, imdisplayname: 'Ada Lovelace', content: '<p>Can you review the PR?</p>' }));

    const result = await fetchQuoteReply('19:chat@thread.v2', ID);

    expect(result).toEqual(ok(QUOTE));
    expect(mockHttp.mock.calls[0][0]).toContain(`/conversations/${encodeURIComponent('19:chat@thread.v2')}/messages/${ID}`);
  });

  it('refuses a deleted message', async () => {
    mockHttp.mockResolvedValueOnce(httpOk({ id: ID, from: ADA, content: '', properties: { deletetime: '1700000001000' } }));

    const result = await fetchQuoteReply('19:chat@thread.v2', ID);

    expect(result).toMatchObject({ ok: false, error: { code: ErrorCode.INVALID_INPUT } });
  });

  it('says which message it could not read', async () => {
    mockHttp.mockResolvedValueOnce(err(createError(ErrorCode.NOT_FOUND, 'Not found')));

    const result = await fetchQuoteReply('19:chat@thread.v2', ID);

    expect(result).toMatchObject({ ok: false, error: { code: ErrorCode.NOT_FOUND, message: `Could not read message ${ID} to quote it: Not found` } });
  });
});

describe('sendMessage with a quote', () => {
  beforeEach(() => {
    mockHttp.mockResolvedValue(ok({ status: 201, headers: new Headers(), data: { OriginalArrivalTime: 1700000005000 } }));
  });

  function sentBody() {
    return JSON.parse((mockHttp.mock.calls[0][1] as { body: string }).body);
  }

  it('starts the message with the quote and lists it in qtdMsgs', async () => {
    const result = await sendMessage('19:chat@thread.v2', 'Done, **merged** it @[Bob](8:orgid:bob)', { quote: QUOTE });

    expect(result.ok).toBe(true);
    const body = sentBody();
    expect(body.messagetype).toBe('RichText/Html');
    expect(body.content.startsWith(QUOTE.html)).toBe(true);
    expect(body.content).toContain('<b>merged</b>');
    expect(JSON.parse(body.properties.qtdMsgs)).toEqual([QUOTE.reference]);
    expect(JSON.parse(body.properties.mentions)).toMatchObject([{ mri: '8:orgid:bob', displayName: 'Bob' }]);
  });

  it('turns a plain-text reply into HTML', async () => {
    await sendMessage('19:chat@thread.v2', 'a < b', { quote: QUOTE, contentType: 'text' });

    const body = sentBody();
    expect(body.messagetype).toBe('RichText/Html');
    expect(body.content).toBe(`${QUOTE.html}<p>a &lt; b</p>`);
  });

  it('refuses a quote on a scheduled message', async () => {
    const result = await sendMessage('19:chat@thread.v2', 'later', { quote: QUOTE, scheduleAt: '2099-01-01T09:00:00Z' });

    expect(result).toMatchObject({ ok: false, error: { code: ErrorCode.INVALID_INPUT } });
    expect(mockHttp).not.toHaveBeenCalled();
  });
});
