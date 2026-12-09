/**
 * Secure session state storage.
 *
 * Stores tokens and browser state in one atomic AES GCM snapshot. A random
 * key is protected by the OS credential store. Session generations reject
 * delayed results after logout, while a process lock serializes updates.
 * Legacy plaintext and version 1 files are migrated after a successful write.
 */

import { scryptSync, createCipheriv, createDecipheriv, randomBytes, randomUUID, createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, rmSync, statSync, chmodSync } from 'node:fs';
import { homedir, hostname, userInfo } from 'node:os';
import { join } from 'node:path';
import { logger } from '../utils/logger.js';
import lockfile from 'proper-lockfile';
import { atomicWrite } from '../utils/atomic-file.js';
import { getStorageKey } from './credential-key.js';
import { isProfileInUse } from '../browser/profile-lock.js';

// ─────────────────────────────────────────────────────────────────────────────
// Types
// ─────────────────────────────────────────────────────────────────────────────

export interface TokenCache {
  sessionId?: string;
  owaToken: string;
  owaTokenExpiry: number;
  graphToken?: string;
  graphTokenExpiry?: number;
  refreshToken: string;
  tenantId?: string;
  upn?: string;
  extractedAt: number;
}

interface EncryptedEnvelope {
  iv: string;
  content: string;
  tag: string;
  version: 1;
}

interface AuthSnapshot {
  generation: string;
  cache: TokenCache | null;
  state: unknown | null;
  savedAt: number | null;
  resetProfile: boolean;
}

// ─────────────────────────────────────────────────────────────────────────────
// Config directory (platform-aware, mirrors msteams-mcp)
// ─────────────────────────────────────────────────────────────────────────────

function getHomeDirSafe(): string | null {
  try { return homedir(); } catch { return null; }
}

function getConfigDir(): string {
  const home = getHomeDirSafe();

  if (process.platform === 'win32') {
    const appData = process.env.APPDATA ?? (home ? join(home, 'AppData', 'Roaming') : null);
    if (appData) return join(appData, 'msoutlook-mcp-server');
  }

  if (home) return join(home, '.msoutlook-mcp-server');

  // Fallback: alongside the dist directory
  return join(process.cwd(), 'msoutlook-mcp-server-data');
}

export const CONFIG_DIR = getConfigDir();
const SESSION_STATE_FILE = 'session-state.json';
const TOKEN_CACHE_FILE   = 'token-cache.json';
const BROWSER_PROFILE    = 'browser-profile';

/** Session considered stale after this many hours (matches msteams-mcp). */
const SESSION_EXPIRY_HOURS = 12;

// ─────────────────────────────────────────────────────────────────────────────
// Paths
// ─────────────────────────────────────────────────────────────────────────────

export function getSessionStatePath(): string  { return join(CONFIG_DIR, SESSION_STATE_FILE); }
export function getTokenCachePath(): string    { return join(CONFIG_DIR, TOKEN_CACHE_FILE); }
export function getBrowserProfileDir(): string { return join(CONFIG_DIR, BROWSER_PROFILE); }
export function getAuthStatePath(): string { return join(CONFIG_DIR, 'auth-state.json'); }

function ensureConfigDir(): void {
  if (!existsSync(CONFIG_DIR)) mkdirSync(CONFIG_DIR, { recursive: true, mode: 0o700 });
  if (process.platform !== 'win32') chmodSync(CONFIG_DIR, 0o700);
}

// ─────────────────────────────────────────────────────────────────────────────
// Legacy decryption for version 1 migration
// ─────────────────────────────────────────────────────────────────────────────

const LEGACY_SALT = 'msoutlook-mcp-credential-salt-v1';

function deriveLegacyKey(): Buffer {
  let machineId: string;
  try {
    machineId = `${hostname()}:${userInfo().username}`;
  } catch {
    machineId = CONFIG_DIR; // safe fallback
  }
  return scryptSync(machineId, LEGACY_SALT, 32) as Buffer;
}

function decryptEnvelope(env: EncryptedEnvelope): string {
  if (env.version !== 1) throw new Error(`Unsupported encryption version: ${env.version}`);
  const key = deriveLegacyKey();
  const iv  = Buffer.from(env.iv, 'hex');
  const tag = Buffer.from(env.tag, 'hex');
  const decipher = createDecipheriv('aes-256-gcm', key, iv);
  decipher.setAuthTag(tag);
  let out = decipher.update(env.content, 'hex', 'utf8');
  out += decipher.final('utf8');
  return out;
}

function isEncryptedEnvelope(v: unknown): v is EncryptedEnvelope {
  if (!v || typeof v !== 'object') return false;
  const o = v as Record<string, unknown>;
  return typeof o.iv === 'string' && typeof o.content === 'string'
      && typeof o.tag === 'string' && o.version === 1;
}

// ─────────────────────────────────────────────────────────────────────────────
// Generic read/write helpers
// ─────────────────────────────────────────────────────────────────────────────

function readSecure<T>(filePath: string): T | null {
  if (!existsSync(filePath)) return null;
  try {
    const parsed: unknown = JSON.parse(readFileSync(filePath, 'utf8'));
    if (isEncryptedEnvelope(parsed)) {
      return JSON.parse(decryptEnvelope(parsed)) as T;
    }
    return parsed as T;
  } catch {
    throw new Error('A legacy credential file could not be read. It has been preserved.');
  }
}

function withStoreLock<T>(operation: () => T): T {
  ensureConfigDir();
  const deadline = Date.now() + 5_000;
  let release: (() => void) | undefined;
  while (!release) {
    try {
      release = lockfile.lockSync(getAuthStatePath(), {
        realpath: false, lockfilePath: `${CONFIG_DIR}.lock`, stale: 120_000,
      });
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code !== 'ELOCKED' || Date.now() >= deadline) throw error;
      Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, 25);
    }
  }
  try { return operation(); } finally { release(); }
}

function emptySnapshot(generation: string = randomUUID()): AuthSnapshot {
  return { generation, cache: null, state: null, savedAt: null, resetProfile: false };
}

function validateCache(cache: unknown): cache is TokenCache {
  if (!cache || typeof cache !== 'object') return false;
  const value = cache as TokenCache;
  return typeof value.owaToken === 'string' && value.owaToken.length > 0
    && typeof value.refreshToken === 'string' && value.refreshToken.length > 0
    && Number.isFinite(value.owaTokenExpiry) && Number.isFinite(value.extractedAt)
    && (value.graphToken === undefined || typeof value.graphToken === 'string')
    && (value.graphTokenExpiry === undefined || Number.isFinite(value.graphTokenExpiry));
}

function persist(snapshot: AuthSnapshot): void {
  if (!snapshot.cache && snapshot.state === null) {
    atomicWrite(getAuthStatePath(), JSON.stringify({
      version: 2, generation: snapshot.generation, cleared: true, resetProfile: snapshot.resetProfile,
    }));
    return;
  }
  const iv = randomBytes(12);
  const cipher = createCipheriv('aes-256-gcm', getStorageKey(CONFIG_DIR, true), iv);
  cipher.setAAD(Buffer.from(`msoutlook-mcp:v2:${snapshot.generation}`));
  const content = Buffer.concat([cipher.update(JSON.stringify(snapshot), 'utf8'), cipher.final()]);
  atomicWrite(getAuthStatePath(), JSON.stringify({
    version: 2, generation: snapshot.generation, iv: iv.toString('hex'),
    content: content.toString('hex'), tag: cipher.getAuthTag().toString('hex'),
  }));
}

function removeLegacyFiles(): void {
  for (const file of [getTokenCachePath(), getSessionStatePath()]) {
    if (existsSync(file)) rmSync(file);
  }
}

function loadSnapshot(): AuthSnapshot {
  if (!existsSync(getAuthStatePath())) {
    const cache = readSecure<unknown>(getTokenCachePath());
    const state = readSecure<unknown>(getSessionStatePath());
    if (cache !== null && !validateCache(cache)) throw new Error('The legacy token cache is invalid.');
    const generation = createHash('sha256').update(JSON.stringify({ cache, state })).digest('hex');
    const snapshot: AuthSnapshot = {
      generation, cache: cache as TokenCache | null, state,
      savedAt: state === null ? null : statSync(getSessionStatePath()).mtimeMs,
      resetProfile: false,
    };
    try {
      persist(snapshot);
      removeLegacyFiles();
    } catch {
      if (!cache && state === null) throw new Error('Credential storage could not be initialized.');
      logger.warn('Credential migration is deferred until secure storage is available. Existing files have been preserved.');
    }
    return snapshot;
  }
  const envelope = JSON.parse(readFileSync(getAuthStatePath(), 'utf8')) as {
    version: number; generation: string; cleared?: boolean; resetProfile?: boolean;
    iv: string; content: string; tag: string;
  };
  if (envelope.version !== 2 || typeof envelope.generation !== 'string') {
    throw new Error('The saved credential format is unsupported.');
  }
  if (envelope.cleared) return { ...emptySnapshot(envelope.generation), resetProfile: envelope.resetProfile === true };
  const decipher = createDecipheriv('aes-256-gcm', getStorageKey(CONFIG_DIR), Buffer.from(envelope.iv, 'hex'));
  decipher.setAAD(Buffer.from(`msoutlook-mcp:v2:${envelope.generation}`));
  decipher.setAuthTag(Buffer.from(envelope.tag, 'hex'));
  const plaintext = Buffer.concat([decipher.update(Buffer.from(envelope.content, 'hex')), decipher.final()]);
  const snapshot = JSON.parse(plaintext.toString('utf8')) as AuthSnapshot;
  if (snapshot.generation !== envelope.generation || (snapshot.cache !== null && !validateCache(snapshot.cache))) {
    throw new Error('The saved credential data is invalid.');
  }
  return snapshot;
}

function readSnapshot(): AuthSnapshot | null {
  try {
    return withStoreLock(loadSnapshot);
  } catch {
    logger.warn('Saved credentials could not be read. Check secure storage access or sign in again.');
    return null;
  }
}

export function getSessionGeneration(): string {
  return withStoreLock(() => loadSnapshot().generation);
}

export function requiresProfileReset(): boolean {
  return readSnapshot()?.resetProfile === true;
}

export function saveSession(expectedGeneration: string, cache: TokenCache, state: unknown): boolean {
  return withStoreLock(() => {
    if (loadSnapshot().generation !== expectedGeneration) return false;
    if (!validateCache(cache)) throw new Error('Refusing to save invalid token data.');
    const generation = randomUUID();
    persist({
      generation, cache: { ...cache, sessionId: generation }, state,
      savedAt: Date.now(), resetProfile: false,
    });
    removeLegacyFiles();
    return true;
  });
}

export function updateTokenCache(expectedSession: string, changes: Partial<TokenCache>): TokenCache | null {
  return withStoreLock(() => {
    const snapshot = loadSnapshot();
    if (!snapshot.cache || snapshot.generation !== expectedSession) return null;
    snapshot.cache = { ...snapshot.cache, ...changes, sessionId: snapshot.generation };
    if (!validateCache(snapshot.cache)) throw new Error('Refusing to save invalid token data.');
    persist(snapshot);
    return snapshot.cache;
  });
}

// ─────────────────────────────────────────────────────────────────────────────
// Session State (Playwright storageState)
// ─────────────────────────────────────────────────────────────────────────────

export function writeSessionState(state: unknown): void {
  withStoreLock(() => {
    const snapshot = loadSnapshot();
    persist({ ...snapshot, state, savedAt: Date.now() });
  });
}
export function readSessionState(): unknown | null { return readSnapshot()?.state ?? null; }
export function hasSessionState(): boolean { return readSessionState() !== null; }

/** Returns the age of the session state file in hours, or null if it doesn't exist. */
export function getSessionAge(): number | null {
  const savedAt = readSnapshot()?.savedAt;
  return savedAt == null ? null : (Date.now() - savedAt) / (1000 * 60 * 60);
}

/** Returns true if the session state is missing or older than SESSION_EXPIRY_HOURS. */
export function isSessionLikelyExpired(): boolean {
  const age = getSessionAge();
  return age === null || age > SESSION_EXPIRY_HOURS;
}

// ─────────────────────────────────────────────────────────────────────────────
// Token Cache
// ─────────────────────────────────────────────────────────────────────────────

export function writeTokenCache(cache: TokenCache): void {
  withStoreLock(() => {
    const snapshot = loadSnapshot();
    if (!validateCache(cache)) throw new Error('Refusing to save invalid token data.');
    persist({ ...snapshot, cache: { ...cache, sessionId: snapshot.generation } });
  });
}
export function readTokenCache(): TokenCache | null {
  const snapshot = readSnapshot();
  return snapshot?.cache ? { ...snapshot.cache, sessionId: snapshot.generation } : null;
}
export function clearTokenCache(): void {
  withStoreLock(() => {
    const snapshot = loadSnapshot();
    persist({ ...snapshot, generation: randomUUID(), cache: null });
  });
}

// ─────────────────────────────────────────────────────────────────────────────
// Full session clear
// ─────────────────────────────────────────────────────────────────────────────

export function clearSession(): void {
  withStoreLock(() => {
    const snapshot = { ...emptySnapshot(), resetProfile: true };
    persist(snapshot);
    removeLegacyFiles();
    const profile = getBrowserProfileDir();
    if (!isProfileInUse(profile)) {
      if (existsSync(profile)) rmSync(profile, { recursive: true, force: true });
      persist({ ...snapshot, resetProfile: false });
    }
  });
}
