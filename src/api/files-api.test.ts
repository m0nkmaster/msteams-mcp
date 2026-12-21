import { describe, it, expect, vi, beforeEach } from 'vitest';
import { httpRequest } from '../utils/http.js';
import { requireMessageAuth, requireSubstrateTokenAsync, getTenantId } from '../utils/auth-guards.js';
import { ok } from '../types/result.js';
import { getSharedFiles, type SharedFile } from './files-api.js';

vi.mock('../utils/http.js', () => ({ httpRequest: vi.fn() }));
vi.mock('../utils/auth-guards.js', async (importOriginal) => ({
  ...(await importOriginal<typeof import('../utils/auth-guards.js')>()),
  requireMessageAuth: vi.fn(),
  requireSubstrateTokenAsync: vi.fn(),
  getTenantId: vi.fn(),
}));

const mockHttp = vi.mocked(httpRequest);

const PATH = 'https://contoso-my.sharepoint.com/personal/ana_contoso_com/Documents/Microsoft Teams Chat Files/demo.mov';
const LINK = 'https://contoso-my.sharepoint.com/:v:/g/personal/ana_contoso_com/EaBcDeFgHiJ';
const SITE_PATH = 'https://contoso.sharepoint.com/sites/Team/Shared Documents/General/plan.docx';
const VIEWER = 'https://contoso.sharepoint.com/sites/Team/_layouts/15/Doc.aspx?sourcedoc=%7B1%7D';

beforeEach(() => {
  vi.clearAllMocks();
  vi.mocked(requireMessageAuth).mockReturnValue(ok({ userMri: '8:orgid:00000000-0000-0000-0000-000000000001' } as never));
  vi.mocked(requireSubstrateTokenAsync).mockResolvedValue(ok('substrate-token'));
  vi.mocked(getTenantId).mockReturnValue('00000000-0000-0000-0000-0000000000aa');
});

describe('getSharedFiles', () => {
  type Case = {
    name: string;
    fileData: { FileUrl?: string | null; WebUrl?: string | null };
    expected: Pick<SharedFile, 'webUrl' | 'shareUrl'>;
  };

  it.each<Case>([
    { name: 'a chat upload keeps the file path and adds its sharing link', fileData: { FileUrl: PATH, WebUrl: LINK }, expected: { webUrl: PATH, shareUrl: LINK } },
    { name: 'a file without a sharing link has no shareUrl', fileData: { FileUrl: SITE_PATH, WebUrl: null }, expected: { webUrl: SITE_PATH } },
    { name: 'a viewer URL is not a sharing link', fileData: { FileUrl: SITE_PATH, WebUrl: VIEWER }, expected: { webUrl: SITE_PATH } },
    { name: 'a sharing link alone is the webUrl, not repeated', fileData: { FileUrl: null, WebUrl: LINK }, expected: { webUrl: LINK } },
  ])('$name', async ({ fileData, expected }) => {
    mockHttp.mockResolvedValue(ok({ status: 200, headers: new Headers(), data: {
      Items: [{ ItemType: 'File', FileData: { FileName: 'demo.mov', FileExtension: 'mov', ...fileData } }],
    } }));

    const result = await getSharedFiles('19:chat@thread.v2');

    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const [file] = result.value.files;
    expect({ webUrl: file.webUrl, shareUrl: file.shareUrl }).toEqual({ shareUrl: undefined, ...expected });
  });
});
