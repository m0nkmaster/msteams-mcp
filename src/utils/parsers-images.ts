/**
 * Pictures pasted in messages. Teams keeps them in its media service (AMS),
 * not in SharePoint, so they are not in the message's file list.
 */

import { decodeHtmlEntities } from './parsers-html.js';

const MEDIA_HOST = /^[a-z0-9-]+\.(?:asm\.skype\.com|asyncgw\.teams\.microsoft\.com)$/;
/** `/v1/objects/{id}/views/{view}`, with a tenant ID before `objects` in some URLs. */
const MEDIA_PATH = /^\/v1\/(?:[0-9a-f-]{36}\/)?objects\/[\w.-]+\/views\/\w+$/i;

/** True for an HTTPS picture URL of the Teams media service (no credentials or port). */
export function isTeamsMediaUrl(url: string | undefined): url is string {
  if (!url) return false;
  let parsed: URL;
  try { parsed = new URL(url); } catch { return false; }
  return parsed.protocol === 'https:' && !parsed.username && !parsed.password && !parsed.port
    && MEDIA_HOST.test(parsed.hostname) && MEDIA_PATH.test(parsed.pathname);
}

/**
 * URLs of the pictures in a message's HTML, without emoji and GIFs; undefined
 * when there are none. The message links the `imgo` view, which is scaled down
 * to 800 pixels, so this returns the original (`imgpsh_fullsize`) instead.
 */
export function parseImageUrls(html: string): string[] | undefined {
  const urls = new Set<string>();
  for (const [tag] of html.matchAll(/<img\b[^>]*>/gi)) {
    if (/\sitemtype=["'][^"']*Emoji["']/i.test(tag)) continue;
    const src = decodeHtmlEntities(/\ssrc=["']([^"']+)["']/i.exec(tag)?.[1] ?? '');
    if (isTeamsMediaUrl(src)) urls.add(src.replace(/\/views\/imgo(?=$|\?)/, '/views/imgpsh_fullsize'));
  }
  return urls.size > 0 ? [...urls] : undefined;
}
