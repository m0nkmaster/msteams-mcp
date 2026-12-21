import { describe, it, expect } from 'vitest';
import { parseMessageFiles } from './parsers-files.js';

const PDF = {
  '@type': 'http://schema.skype.com/File',
  version: 2,
  id: 'file-1',
  itemid: 'file-1',
  fileName: 'report.pdf',
  fileType: 'pdf',
  title: 'report.pdf',
  type: 'pdf',
  objectUrl: 'https://contoso-my.sharepoint.com/personal/ana_contoso_com/Documents/Microsoft Teams Chat Files/report.pdf',
  fileInfo: {
    fileUrl: 'https://contoso-my.sharepoint.com/personal/ana_contoso_com/Documents/Microsoft Teams Chat Files/report.pdf',
    shareUrl: 'https://contoso-my.sharepoint.com/:b:/g/personal/ana_contoso_com/abc',
  },
};

describe('parseMessageFiles', () => {
  it.each([
    {
      name: 'JSON string with one file',
      properties: { files: JSON.stringify([PDF]) },
      expected: [{ name: 'report.pdf', type: 'pdf', url: PDF.objectUrl }],
    },
    {
      name: 'array instead of a string',
      properties: { files: [PDF] },
      expected: [{ name: 'report.pdf', type: 'pdf', url: PDF.objectUrl }],
    },
    {
      name: 'title, type and fileInfo.fileUrl when the main fields are missing',
      properties: { files: JSON.stringify([{ title: 'notes.txt', type: 'txt', fileInfo: { fileUrl: 'https://contoso.sharepoint.com/sites/team/Shared Documents/notes.txt' } }]) },
      expected: [{ name: 'notes.txt', type: 'txt', url: 'https://contoso.sharepoint.com/sites/team/Shared Documents/notes.txt' }],
    },
    {
      name: 'entries without a name are skipped',
      properties: { files: JSON.stringify([{ objectUrl: 'https://contoso.sharepoint.com/x' }, null, 'x', PDF]) },
      expected: [{ name: 'report.pdf', type: 'pdf', url: PDF.objectUrl }],
    },
    { name: 'empty list', properties: { files: '[]' }, expected: undefined },
    { name: 'invalid JSON', properties: { files: '[{' }, expected: undefined },
    { name: 'not a list', properties: { files: '{"fileName":"a.txt"}' }, expected: undefined },
    { name: 'no files property', properties: {}, expected: undefined },
    { name: 'no properties', properties: undefined, expected: undefined },
  ])('$name', ({ properties, expected }) => {
    expect(parseMessageFiles({ properties })).toEqual(expected);
  });
});
