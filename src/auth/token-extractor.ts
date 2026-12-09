/**
 * Extract MSAL tokens from Outlook Web App's localStorage.
 *
 * OWA uses MSAL and stores access tokens, refresh tokens, and ID tokens
 * in localStorage under keys like:
 *   msal.3|{accountId}|login.windows.net|accesstoken|{clientId}|{tenantId}|{scopes}
 *   msal.3|{accountId}|login.windows.net|refreshtoken|{clientId}|||
 *
 * MSAL browser v4+ may encrypt these values ({id, nonce, data}) unless KMSI
 * was selected. Pass Playwright cookies so encrypted entries can be decrypted.
 */

import { logger } from '../utils/logger.js';
import { OWA_CLIENT_ID } from '../constants.js';
import { resolveMsalLocalStorage, type PlaywrightCookie } from './msal-decrypt.js';

// ─────────────────────────────────────────────────────────────────────────────
// Types
// ─────────────────────────────────────────────────────────────────────────────

export interface ExtractedTokens {
  owaToken: string;
  owaTokenExpiry: Date;
  graphToken?: string;
  graphTokenExpiry?: Date;
  refreshToken: string;
  tenantId?: string;
  upn?: string;
}

interface MsalEntry {
  secret: string;
  credentialType?: string;
  target?: string;
  expiresOn?: string;
  realm?: string;
  homeAccountId?: string;
  clientId?: string;
  environment?: string;
  username?: string;
  tenantId?: string;
  localAccountId?: string;
}

interface JwtPayload {
  exp?: number;
  aud?: string;
  upn?: string;
  preferred_username?: string;
  tid?: string;
  appid?: string;
}

// ─────────────────────────────────────────────────────────────────────────────
// JWT utilities
// ─────────────────────────────────────────────────────────────────────────────

function decodeJwtPayload(token: string): JwtPayload | null {
  try {
    const parts = token.split('.');
    if (parts.length < 2) return null;
    // Handle base64url encoding
    const b64 = parts[1].replace(/-/g, '+').replace(/_/g, '/');
    const padded = b64 + '='.repeat((4 - (b64.length % 4)) % 4);
    return JSON.parse(Buffer.from(padded, 'base64').toString('utf8')) as JwtPayload;
  } catch {
    return null;
  }
}

function getJwtExpiry(token: string): Date | null {
  const payload = decodeJwtPayload(token);
  if (!payload?.exp || typeof payload.exp !== 'number') return null;
  return new Date(payload.exp * 1000);
}

// ─────────────────────────────────────────────────────────────────────────────
// Extraction from Playwright storageState localStorage entries
// ─────────────────────────────────────────────────────────────────────────────

/**
 * Extract all MSAL tokens from the Playwright storageState localStorage array.
 *
 * @param localStorage Array of {name, value} entries from Playwright storageState
 * @param cookies Playwright cookies (needed to decrypt MSAL v4 encrypted cache)
 */
export async function extractTokensFromLocalStorage(
  localStorage: Array<{ name: string; value: string }>,
  cookies?: PlaywrightCookie[],
  origin?: string,
): Promise<ExtractedTokens | null> {
  const resolved = await resolveMsalLocalStorage(localStorage, cookies, origin);
  const entries: Array<{ key: string; entry: MsalEntry; account: string }> = [];
  let active: { homeAccountId?: string; tenantId?: string } | undefined;
  for (const { name: key, value } of resolved) {
    if (!key.startsWith('msal.')) continue;
    try {
      const entry = JSON.parse(value) as MsalEntry;
      if (!entry || typeof entry !== 'object') continue;
      if (!entry.clientId && (key.includes('accesstoken') || key.includes('refreshtoken'))) {
        entry.clientId = key.split('|')[4];
      }
      if (key.includes(OWA_CLIENT_ID)
        && (key.endsWith('.active-account') || key.endsWith('.active-account-filters'))) {
        active = entry;
      }
      entries.push({ key, entry, account: entry.homeAccountId ?? key.split('|')[1] ?? '' });
    } catch {
      continue;
    }
  }

  const access = entries.flatMap(item => {
    const { key, entry } = item;
    if (!item.account || !key.includes('accesstoken') || typeof entry.secret !== 'string'
      || entry.clientId !== OWA_CLIENT_ID) return [];
    let expiry = getJwtExpiry(entry.secret);
    if (!expiry) {
      const expiresOn = Number(entry.expiresOn);
      if (Number.isFinite(expiresOn) && expiresOn > 0) expiry = new Date(expiresOn * 1000);
    }
    if (!expiry || !Number.isFinite(expiry.getTime()) || expiry.getTime() <= Date.now()) return [];
    const payload = decodeJwtPayload(entry.secret);
    return [{ ...item, expiry, payload, tenant: entry.realm ?? payload?.tid }];
  });
  const owaCandidates = access.filter(({ entry, account, tenant }) =>
    entry.target?.includes('outlook.office.com')
    && (!active?.homeAccountId || active.homeAccountId === account)
    && (!active?.tenantId || active.tenantId === tenant),
  );
  const identities = new Set(owaCandidates.map(item => `${item.account}:${item.tenant ?? ''}`));
  if (identities.size !== 1) {
    logger.debug('No unambiguous Outlook account was found in the MSAL cache');
    return null;
  }
  const selected = owaCandidates.sort((a, b) => b.expiry.getTime() - a.expiry.getTime())[0];
  const refresh = entries.find(({ key, entry, account }) =>
    key.includes('refreshtoken') && entry.clientId === OWA_CLIENT_ID
    && account === selected.account && typeof entry.secret === 'string' && entry.secret.length > 0,
  );
  if (!refresh) return null;
  const graph = access
    .filter(item => item.account === selected.account && item.tenant === selected.tenant
      && item.entry.target?.includes('graph.microsoft.com'))
    .sort((a, b) => b.expiry.getTime() - a.expiry.getTime())[0];
  const accountInfo = entries.find(item => item.account === selected.account && item.entry.username
    && (!item.entry.realm || item.entry.realm === selected.tenant))?.entry;

  return {
    owaToken: selected.entry.secret,
    owaTokenExpiry: selected.expiry,
    graphToken: graph?.entry.secret,
    graphTokenExpiry: graph?.expiry,
    refreshToken: refresh.entry.secret,
    tenantId: selected.tenant,
    upn: accountInfo?.username ?? selected.payload?.upn ?? selected.payload?.preferred_username,
  };
}

/** Shape of the relevant parts of a Playwright storageState. */
export interface StorageState {
  cookies?: PlaywrightCookie[];
  origins?: Array<{
    origin: string;
    localStorage: Array<{ name: string; value: string }>;
  }>;
}

/**
 * Hostnames that may hold OWA MSAL localStorage.
 * Prefer the unified cloud.microsoft app host; keep legacy office.com / office365.com
 * for sessions that have not redirected yet (MC950871 / Microsoft 365 endpoint list).
 */
const OWA_STORAGE_HOSTS = [
  'outlook.cloud.microsoft',
  'outlook.office.com',
  'outlook.office365.com',
] as const;

/**
 * Get the localStorage array from a Playwright storageState for the OWA origin.
 */
export function getOwaLocalStorage(
  state: StorageState,
): Array<{ name: string; value: string }> | null {
  const origins = state.origins;
  if (!origins?.length) return null;

  for (const host of OWA_STORAGE_HOSTS) {
    const match = origins.find(o => {
      try {
        const url = new URL(o.origin);
        return url.protocol === 'https:' && url.hostname === host;
      } catch {
        return false;
      }
    });
    if (match) return match.localStorage;
  }
  return null;
}
