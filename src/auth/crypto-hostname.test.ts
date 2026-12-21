/**
 * The hostname can change with the network. Saved data must still open.
 */

import { beforeEach, describe, expect, it, vi } from 'vitest';
import * as os from 'os';
import { encrypt, decrypt, type EncryptedData } from './crypto.js';

vi.mock('os', async importOriginal => ({
  ...await importOriginal<typeof import('os')>(),
  hostname: vi.fn(),
  userInfo: () => ({ username: 'alice' }),
}));

/** Written by version 0.33.2 on `laptop.local`, as user `alice`. */
const FROM_OLDER_VERSION: EncryptedData = {
  iv: 'cdd5f01fbc81ced22b1d128fcfd14448',
  content: '65929654d518244f9fa559ee853ea3a01bdcefc121e5dc4bfa',
  tag: '3f2bd777f65d8162fe08f1e15fd4e10a',
  version: 1,
};

describe('hostname changes', () => {
  beforeEach(() => {
    vi.mocked(os.hostname).mockReturnValue('laptop.local');
  });

  it('decrypts data that was saved with another hostname', () => {
    const encrypted = encrypt('secret');
    vi.mocked(os.hostname).mockReturnValue('laptop.lan');
    expect(decrypt(encrypted)).toBe('secret');
  });

  it('decrypts data from an older version, which has no hostname', () => {
    expect(decrypt(FROM_OLDER_VERSION)).toBe('saved by an older version');
  });

  it('writes data that an older version can read with the same hostname', () => {
    const { iv, content, tag, version } = encrypt('secret');
    expect(decrypt({ iv, content, tag, version })).toBe('secret');
    expect(version).toBe(1);
  });

  it('cannot decrypt data from an older version after the hostname changed', () => {
    vi.mocked(os.hostname).mockReturnValue('laptop.lan');
    expect(() => decrypt(FROM_OLDER_VERSION)).toThrow();
  });
});
