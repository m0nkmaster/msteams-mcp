import { describe, it, expect } from 'vitest';
import { isTeamsMediaUrl, parseImageUrls } from './parsers-images.js';

const OBJECT = 'https://us-api.asm.skype.com/v1/objects/0-eus-d1-0123456789abcdef';
const img = (src: string, itemtype = 'AMSImage') =>
  `<img alt="image" src="${src}" itemscope="png" itemtype="http://schema.skype.com/${itemtype}" width="400" height="250">`;

describe('isTeamsMediaUrl', () => {
  it.each<{ name: string; url: string; want: boolean }>([
    { name: 'a pasted picture', url: `${OBJECT}/views/imgo`, want: true },
    { name: 'the async gateway', url: 'https://us-prod.asyncgw.teams.microsoft.com/v1/objects/0-eus-d1-01/views/imgt2_anim?v=1', want: true },
    { name: 'the async gateway with a tenant ID', url: 'https://us-prod.asyncgw.teams.microsoft.com/v1/00000000-0000-4000-8000-000000000000/objects/0-eus-d1-01/views/imgo', want: true },
    { name: 'plain HTTP', url: `${OBJECT}/views/imgo`.replace('https:', 'http:'), want: false },
    { name: 'a look-alike host', url: 'https://us-api.asm.skype.com.evil.example/v1/objects/0-eus-d1-01/views/imgo', want: false },
    { name: 'a host that only ends the same', url: 'https://evilasm.skype.com/v1/objects/0-eus-d1-01/views/imgo', want: false },
    { name: 'credentials in the URL', url: 'https://user:pass@us-api.asm.skype.com/v1/objects/0-eus-d1-01/views/imgo', want: false },
    { name: 'another port', url: 'https://us-api.asm.skype.com:8443/v1/objects/0-eus-d1-01/views/imgo', want: false },
    { name: 'another path on the same host', url: 'https://us-api.asm.skype.com/v1/skypetokenauth', want: false },
    { name: 'a path that climbs out', url: `${OBJECT}/views/../../../skypetokenauth`, want: false },
    { name: 'a SharePoint file', url: 'https://contoso.sharepoint.com/sites/x/a.png', want: false },
    { name: 'not a URL', url: 'imgo', want: false },
  ])('$name: $want', ({ url, want }) => {
    expect(isTeamsMediaUrl(url)).toBe(want);
  });
});

describe('parseImageUrls', () => {
  it.each<{ name: string; html: string; want: string[] | undefined }>([
    { name: 'a pasted picture, in full size', html: `<p>See ${img(`${OBJECT}/views/imgo`)}</p>`, want: [`${OBJECT}/views/imgpsh_fullsize`] },
    { name: 'two pictures in order', html: img(`${OBJECT}2/views/imgo`) + img(`${OBJECT}1/views/imgo`), want: [`${OBJECT}2/views/imgpsh_fullsize`, `${OBJECT}1/views/imgpsh_fullsize`] },
    { name: 'the same picture twice', html: img(`${OBJECT}/views/imgo`).repeat(2), want: [`${OBJECT}/views/imgpsh_fullsize`] },
    { name: 'another view stays as it is', html: img(`${OBJECT}/views/imgt1_anim`), want: [`${OBJECT}/views/imgt1_anim`] },
    { name: 'an escaped query string', html: img(`${OBJECT}/views/imgo?v=1&amp;w=2`), want: [`${OBJECT}/views/imgpsh_fullsize?v=1&w=2`] },
    { name: 'a custom emoji', html: img(`${OBJECT}/views/imgt2_anim`, 'CustomEmoji'), want: undefined },
    { name: 'a GIF from another site', html: img('https://media.giphy.com/media/x/giphy.gif', 'Giphy'), want: undefined },
    { name: 'text only', html: '<p>imgo</p>', want: undefined },
    { name: 'empty content', html: '', want: undefined },
  ])('$name', ({ html, want }) => {
    expect(parseImageUrls(html)).toEqual(want);
  });
});
