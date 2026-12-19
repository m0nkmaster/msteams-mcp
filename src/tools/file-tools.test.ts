import { describe, it, expect, vi, beforeEach } from 'vitest';
import { invokeTool } from './registry.js';
import { downloadFile } from '../api/graph-files-api.js';
import { downloadPicture } from '../api/teams-media-api.js';
import { ok } from '../types/result.js';

vi.mock('../api/graph-files-api.js', async importOriginal => ({
  ...await importOriginal<typeof import('../api/graph-files-api.js')>(),
  downloadFile: vi.fn(),
}));
vi.mock('../api/teams-media-api.js', () => ({ downloadPicture: vi.fn() }));

const saved = (contentType: string) => ok({ outputPath: '/tmp/out', size: 1, contentType, sha256: 'x' });

beforeEach(() => {
  vi.mocked(downloadFile).mockResolvedValue(saved('from Graph'));
  vi.mocked(downloadPicture).mockResolvedValue(saved('from the media service'));
});

describe('teams_download_file', () => {
  it.each([
    { name: 'a pasted picture', url: 'https://us-api.asm.skype.com/v1/objects/0-eus-d1-01/views/imgpsh_fullsize', want: 'from the media service' },
    { name: 'a SharePoint file', url: 'https://contoso.sharepoint.com/sites/x/a.png', want: 'from Graph' },
    { name: 'any other URL, which downloadFile rejects', url: 'https://example.com/a.png', want: 'from Graph' },
  ])('downloads $name', async ({ url, want }) => {
    expect(await invokeTool('teams_download_file', { url, outputPath: '/tmp/out' })).toMatchObject({ success: true, data: { contentType: want } });
  });
});
