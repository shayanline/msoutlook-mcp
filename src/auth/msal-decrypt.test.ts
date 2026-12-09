import { describe, expect, it, vi } from 'vitest';
import { randomBytes, webcrypto } from 'node:crypto';
import { OWA_CLIENT_ID } from '../constants.js';
import { loadMsalEncryptionKey, resolveMsalLocalStorage } from './msal-decrypt.js';

vi.mock('../utils/logger.js', () => ({ logger: { debug: vi.fn() } }));

const origin = 'https://outlook.cloud.microsoft';

async function encryptedFixture() {
  const baseKey = randomBytes(32);
  const nonce = randomBytes(16);
  const imported = await webcrypto.subtle.importKey('raw', baseKey, 'HKDF', false, ['deriveKey']);
  const key = await webcrypto.subtle.deriveKey({
    name: 'HKDF', hash: 'SHA-256', salt: nonce,
    info: new TextEncoder().encode(OWA_CLIENT_ID),
  }, imported, { name: 'AES-GCM', length: 256 }, false, ['encrypt']);
  const plaintext = { secret: 'synthetic-token', expiresOn: '2000000000' };
  const data = await webcrypto.subtle.encrypt({ name: 'AES-GCM', iv: new Uint8Array(12) },
    key, new TextEncoder().encode(JSON.stringify(plaintext)));
  const item = {
    name: `msal.3|account|accesstoken|${OWA_CLIENT_ID}`,
    value: JSON.stringify({
      id: 'key-a', nonce: nonce.toString('base64url'), data: Buffer.from(data).toString('base64url'),
      lastUpdatedAt: '2026-01-01',
    }),
  };
  const cookie = {
    name: 'msal.cache.encryption', domain: '.outlook.cloud.microsoft',
    value: encodeURIComponent(JSON.stringify({ id: 'key-a', key: baseKey.toString('base64url') })),
  };
  return { item, cookie, plaintext };
}

describe('MSAL cookie selection', () => {
  it('uses the matching origin and key ID even when another cookie appears first', async () => {
    const { item, cookie, plaintext } = await encryptedFixture();
    const wrong = {
      ...cookie, domain: 'login.microsoftonline.com',
      value: JSON.stringify({ id: 'key-b', key: randomBytes(32).toString('base64url') }),
    };
    const result = await resolveMsalLocalStorage([item], [wrong, cookie], origin);
    expect(JSON.parse(result[0].value)).toMatchObject({ ...plaintext, lastUpdatedAt: '2026-01-01' });
  });

  it('does not use an identically named key from another origin', async () => {
    const { item, cookie } = await encryptedFixture();
    expect(await resolveMsalLocalStorage([item], [{ ...cookie, domain: 'login.microsoftonline.com' }], origin))
      .toEqual([]);
  });

  it('ignores malformed cookies while looking for the matching key', async () => {
    const { item, cookie } = await encryptedFixture();
    expect(await resolveMsalLocalStorage([item], [
      { ...cookie, value: '%' }, { ...cookie, value: '{}' }, cookie,
    ], origin)).toHaveLength(1);
  });

  it('skips entries whose key is no longer available', async () => {
    const { item } = await encryptedFixture();
    expect(await resolveMsalLocalStorage([item])).toEqual([]);
    expect(await loadMsalEncryptionKey([])).toBeNull();
  });

  it('rejects corrupted ciphertext without returning token data', async () => {
    const { item, cookie } = await encryptedFixture();
    const value = JSON.parse(item.value);
    value.data = 'invalid';
    expect(await resolveMsalLocalStorage([{ ...item, value: JSON.stringify(value) }], [cookie], origin)).toEqual([]);
  });

  it('preserves plaintext entries and unrelated storage', async () => {
    const entries = [
      { name: 'preference', value: 'dark' },
      { name: 'msal.invalid', value: '{invalid' },
      { name: 'msal.token', value: JSON.stringify({ secret: 'fixture' }) },
    ];
    expect(await resolveMsalLocalStorage(entries)).toEqual(entries);
  });
});
