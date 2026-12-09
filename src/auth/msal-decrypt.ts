/**
 * Decrypt MSAL Browser v4+ encrypted localStorage cache entries.
 *
 * Starting with MSAL browser v4, tokens in localStorage are AES-GCM encrypted
 * (unless the user selected "Keep me signed in"). The base key lives in the
 * session cookie `msal.cache.encryption`. This mirrors @azure/msal-browser's
 * BrowserCrypto.decrypt / LocalStorage.decryptData.
 */

import { webcrypto } from 'node:crypto';
import { logger } from '../utils/logger.js';
import { OWA_CLIENT_ID } from '../constants.js';

const ENCRYPTION_COOKIE = 'msal.cache.encryption';

export interface PlaywrightCookie {
  name: string;
  value: string;
  domain?: string;
}

interface EncryptedMsalEntry {
  id: string;
  nonce: string;
  data: string;
  lastUpdatedAt?: string;
}

interface MsalEncryptionKey {
  id: string;
  key: CryptoKey;
}

function base64DecToArr(base64String: string): Uint8Array {
  let encoded = base64String.replace(/-/g, '+').replace(/_/g, '/');
  switch (encoded.length % 4) {
    case 0:
      break;
    case 2:
      encoded += '==';
      break;
    case 3:
      encoded += '=';
      break;
    default:
      throw new Error('invalid base64');
  }
  return new Uint8Array(Buffer.from(encoded, 'base64'));
}

export function isEncryptedMsalEntry(entry: unknown): entry is EncryptedMsalEntry {
  if (!entry || typeof entry !== 'object') return false;
  const e = entry as Record<string, unknown>;
  return typeof e.id === 'string'
    && typeof e.nonce === 'string'
    && typeof e.data === 'string'
    && !e.secret;
}

function getEncryptionContext(key: string, clientId = OWA_CLIENT_ID): string {
  return key.includes(clientId) ? clientId : '';
}

async function generateHKDF(baseKey: Uint8Array): Promise<CryptoKey> {
  return webcrypto.subtle.importKey('raw', baseKey, 'HKDF', false, ['deriveKey']);
}

async function deriveKey(baseKey: CryptoKey, nonce: Uint8Array, context: string): Promise<CryptoKey> {
  return webcrypto.subtle.deriveKey(
    {
      name: 'HKDF',
      salt: nonce,
      hash: 'SHA-256',
      info: new TextEncoder().encode(context),
    },
    baseKey,
    { name: 'AES-GCM', length: 256 },
    false,
    ['encrypt', 'decrypt'],
  );
}

async function decryptPayload(
  baseKey: CryptoKey,
  nonce: string,
  context: string,
  encryptedData: string,
): Promise<string> {
  const encodedData = base64DecToArr(encryptedData);
  const derivedKey = await deriveKey(baseKey, base64DecToArr(nonce), context);
  const decrypted = await webcrypto.subtle.decrypt(
    {
      name: 'AES-GCM',
      iv: new Uint8Array(12),
    },
    derivedKey,
    encodedData,
  );
  return new TextDecoder().decode(decrypted);
}

/**
 * Parse the msal.cache.encryption cookie into an HKDF CryptoKey + key id.
 */
export async function loadMsalEncryptionKey(
  cookies: PlaywrightCookie[] | undefined,
  keyId?: string,
  origin?: string,
): Promise<MsalEncryptionKey | null> {
  const hostname = origin ? new URL(origin).hostname : undefined;
  for (const cookie of cookies ?? []) {
    if (cookie.name !== ENCRYPTION_COOKIE) continue;
    if (hostname && cookie.domain) {
      const domain = cookie.domain.replace(/^\./, '').toLowerCase();
      if (hostname !== domain && !hostname.endsWith(`.${domain}`)) continue;
    }
    try {
      const parsed = JSON.parse(decodeURIComponent(cookie.value)) as { key?: string; id?: string };
      if (!parsed?.key || !parsed?.id || (keyId && parsed.id !== keyId)) continue;
      return { id: parsed.id, key: await generateHKDF(base64DecToArr(parsed.key)) };
    } catch {
      logger.debug('An invalid MSAL encryption cookie was ignored');
    }
  }
  return null;
}

/**
 * Resolve MSAL localStorage entries, decrypting v4 encrypted payloads when possible.
 * Returns a new array of {name, value} suitable for extractTokensFromLocalStorage.
 */
export async function resolveMsalLocalStorage(
  localStorage: Array<{ name: string; value: string }>,
  cookies?: PlaywrightCookie[],
  origin?: string,
): Promise<Array<{ name: string; value: string }>> {
  const keys = new Map<string, MsalEncryptionKey | null>();
  let decryptedCount = 0;
  let decryptFailures = 0;
  const resolved: Array<{ name: string; value: string }> = [];

  for (const item of localStorage) {
    const key = item.name;
    if (!key.startsWith('msal.')) {
      resolved.push(item);
      continue;
    }

    let entry: unknown;
    try {
      entry = JSON.parse(item.value);
    } catch {
      resolved.push(item);
      continue;
    }

    if (!isEncryptedMsalEntry(entry)) {
      resolved.push(item);
      continue;
    }

    if (!keys.has(entry.id)) {
      keys.set(entry.id, await loadMsalEncryptionKey(cookies, entry.id, origin));
    }
    const encryption = keys.get(entry.id);
    if (!encryption) {
      decryptFailures++;
      continue;
    }

    try {
      const plaintext = await decryptPayload(
        encryption.key,
        entry.nonce,
        getEncryptionContext(key),
        entry.data,
      );
      const decrypted = JSON.parse(plaintext) as Record<string, unknown>;
      if (entry.lastUpdatedAt && !decrypted.lastUpdatedAt) {
        decrypted.lastUpdatedAt = entry.lastUpdatedAt;
      }
      resolved.push({ name: key, value: JSON.stringify(decrypted) });
      decryptedCount++;
    } catch {
      decryptFailures++;
      logger.debug('An MSAL cache entry could not be decrypted');
    }
  }

  if (decryptedCount || decryptFailures) {
    logger.debug('MSAL localStorage decrypt summary', {
      decryptedCount,
      decryptFailures,
    });
  }

  return resolved;
}
