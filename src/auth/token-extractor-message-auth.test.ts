import { describe, expect, it } from 'vitest';
import { extractMessageAuth } from './token-extractor.js';
import type { SessionState } from './session-store.js';

const jwt = (claims: object) => `eyJhbGciOiJub25lIn0.${Buffer.from(JSON.stringify(claims)).toString('base64url')}.sig`;
const nowSec = Math.floor(Date.now() / 1000);

const skypeToken = jwt({ skypeid: 'orgid:user-1', exp: nowSec + 3600 });
const cookie = (name: string, value: string, domain: string, expires: number) =>
  ({ name, value, domain, path: '/', expires });
const authCookie = (token: string, domain: string, expires: number) =>
  cookie('authtoken', `Bearer%3D${encodeURIComponent(token)}`, domain, expires);
const state = (cookies: SessionState['cookies']): SessionState => ({ cookies, origins: [] });

describe('extractMessageAuth', () => {
  it('reads the authtoken a sign-in left on teams.cloud.microsoft', () => {
    const authToken = jwt({ oid: 'user-1', exp: nowSec + 3600 });
    const result = extractMessageAuth(state([
      cookie('skypetoken_asm', skypeToken, '.asyncgw.teams.microsoft.com', nowSec + 3600),
      authCookie(authToken, 'teams.cloud.microsoft', nowSec + 3600),
    ]));
    expect(result).toEqual({ skypeToken, authToken, userMri: '8:orgid:user-1' });
  });

  it('prefers the cookie that expires last when several Teams hosts hold one', () => {
    const stale = jwt({ oid: 'user-1', exp: nowSec - 60 });
    const fresh = jwt({ oid: 'user-1', exp: nowSec + 3600 });
    const result = extractMessageAuth(state([
      cookie('skypetoken_asm', skypeToken, '.asyncgw.teams.microsoft.com', nowSec + 3600),
      authCookie(stale, 'teams.microsoft.com', nowSec - 60),
      authCookie(fresh, 'teams.cloud.microsoft', nowSec + 3600),
    ]));
    expect(result?.authToken).toBe(fresh);
  });

  it('ignores cookies of hosts that are not Teams', () => {
    const authToken = jwt({ oid: 'user-1', exp: nowSec + 3600 });
    const result = extractMessageAuth(state([
      cookie('skypetoken_asm', skypeToken, '.asyncgw.teams.microsoft.com', nowSec + 3600),
      authCookie(authToken, 'notteams.microsoft.com.example', nowSec + 3600),
    ]));
    expect(result).toBeNull();
  });
});
