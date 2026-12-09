import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import { writeFileSync, existsSync, readFileSync, unlinkSync, utimesSync } from 'node:fs';
import { createCipheriv, scryptSync, randomBytes } from 'node:crypto';
import { hostname, userInfo } from 'node:os';
import { spawn } from 'node:child_process';
import { getStorageKey } from './credential-key.js';
import { isProfileInUse } from '../browser/profile-lock.js';

const osState = vi.hoisted(() => ({
  home: `/tmp/outlook-store-${Date.now()}-${Math.random().toString(36).slice(2)}`,
  throwHome: false,
  throwUserInfo: false,
}));

vi.mock('node:os', async (importOriginal) => {
  const actual = await importOriginal<typeof import('node:os')>();
  return {
    ...actual,
    homedir: () => {
      if (osState.throwHome) throw new Error('no home');
      return osState.home;
    },
    userInfo: ((...args: unknown[]) => {
      if (osState.throwUserInfo) throw new Error('no user');
      // @ts-expect-error pass-through
      return actual.userInfo(...args);
    }) as typeof actual.userInfo,
  };
});
vi.mock('./credential-key.js', () => ({ getStorageKey: vi.fn(() => Buffer.alloc(32, 7)) }));
vi.mock('../browser/profile-lock.js', () => ({ isProfileInUse: vi.fn(() => false) }));

import * as store from './session-store.js';

const sampleCache = {
  owaToken: 'owa',
  owaTokenExpiry: Date.now() + 100000,
  graphToken: 'graph',
  graphTokenExpiry: Date.now() + 100000,
  refreshToken: 'rt',
  tenantId: 'tid',
  upn: 'me@x.com',
  extractedAt: Date.now(),
};

function legacyCache(machineId: string): string {
  const iv = randomBytes(16);
  const key = scryptSync(machineId, 'msoutlook-mcp-credential-salt-v1', 32);
  const cipher = createCipheriv('aes-256-gcm', key, iv);
  const content = Buffer.concat([cipher.update(JSON.stringify(sampleCache), 'utf8'), cipher.final()]);
  return JSON.stringify({
    version: 1, iv: iv.toString('hex'), content: content.toString('hex'),
    tag: cipher.getAuthTag().toString('hex'),
  });
}

beforeEach(() => {
  vi.spyOn(process.stderr, 'write').mockImplementation(() => true);
  vi.mocked(getStorageKey).mockReset().mockReturnValue(Buffer.alloc(32, 7));
  vi.mocked(isProfileInUse).mockReturnValue(false);
});

afterEach(() => {
  store.clearSession();
  vi.restoreAllMocks();
});

describe('paths', () => {
  it('builds paths under the config directory', () => {
    expect(store.getSessionStatePath()).toContain('.msoutlook-mcp-server');
    expect(store.getTokenCachePath()).toContain('token-cache.json');
    expect(store.getBrowserProfileDir()).toContain('browser-profile');
    expect(store.CONFIG_DIR).toBe(osState.home + '/.msoutlook-mcp-server');
  });
});

describe('token cache round trip', () => {
  it('returns null when the cache file is missing', () => {
    expect(store.readTokenCache()).toBeNull();
  });

  it('writes encrypted and reads back the same data', () => {
    store.writeTokenCache(sampleCache);
    const raw = readFileSync(store.getAuthStatePath(), 'utf8');
    expect(raw).toContain('"iv"');
    expect(JSON.parse(raw).version).toBe(2);
    expect(raw).not.toContain('owa');
    expect(store.readTokenCache()).toMatchObject(sampleCache);
  });

  it('clearTokenCache removes the file', () => {
    store.writeTokenCache(sampleCache);
    store.clearTokenCache();
    expect(store.readTokenCache()).toBeNull();
  });

  it('clearTokenCache is a no-op when nothing is cached', () => {
    expect(() => store.clearTokenCache()).not.toThrow();
  });
});

describe('session state', () => {
  it('round trips arbitrary state and reports presence', () => {
    expect(store.hasSessionState()).toBe(false);
    const state = { cookies: [{ name: 'a' }], origins: [] };
    store.writeSessionState(state);
    expect(store.hasSessionState()).toBe(true);
    expect(store.readSessionState()).toEqual(state);
  });

  it('reports session age and expiry', () => {
    expect(store.getSessionAge()).toBeNull();
    expect(store.isSessionLikelyExpired()).toBe(true);

    store.writeSessionState({ x: 1 });
    expect(store.getSessionAge()).toBeLessThan(1);
    expect(store.isSessionLikelyExpired()).toBe(false);

    const later = Date.now() + 13 * 3600_000;
    vi.spyOn(Date, 'now').mockReturnValue(later);
    expect(store.getSessionAge()).toBeGreaterThan(12);
    expect(store.isSessionLikelyExpired()).toBe(true);
  });
});

describe('legacy and error handling', () => {
  it('migrates version 1 encryption without losing the existing credentials', () => {
    store.clearSession();
    unlinkSync(store.getAuthStatePath());
    writeFileSync(store.getTokenCachePath(), legacyCache(`${hostname()}:${userInfo().username}`));
    const browserState = { cookies: [{ name: 'fixture', value: 'synthetic' }], origins: [] };
    writeFileSync(store.getSessionStatePath(), JSON.stringify(browserState));
    const old = Date.now() / 1000 - 13 * 3600;
    utimesSync(store.getSessionStatePath(), old, old);
    expect(store.readTokenCache()).toMatchObject(sampleCache);
    expect(store.readSessionState()).toEqual(browserState);
    expect(store.getSessionAge()).toBeGreaterThan(12);
    expect(JSON.parse(readFileSync(store.getAuthStatePath(), 'utf8')).version).toBe(2);
    expect(existsSync(store.getTokenCachePath())).toBe(false);
  });

  it('migrates a plaintext file to encrypted on read', () => {
    store.writeSessionState({ seed: true }); // ensures config dir exists
    unlinkSync(store.getAuthStatePath());
    const p = store.getTokenCachePath();
    writeFileSync(p, JSON.stringify(sampleCache), 'utf8');

    const read = store.readTokenCache();
    expect(read).toMatchObject(sampleCache);
    expect(existsSync(p)).toBe(false);
    const migrated = readFileSync(store.getAuthStatePath(), 'utf8');
    expect(migrated).toContain('"iv"');
  });

  it('returns null when the file contains invalid JSON', () => {
    store.writeSessionState({ seed: true });
    writeFileSync(store.getAuthStatePath(), '{not valid json', 'utf8');
    expect(store.readTokenCache()).toBeNull();
  });
});

describe('clearSession', () => {
  it('removes credentials and retains a generation tombstone to reject pending refreshes', () => {
    store.writeTokenCache(sampleCache);
    expect(existsSync(store.CONFIG_DIR)).toBe(true);
    store.clearSession();
    expect(store.readTokenCache()).toBeNull();
    expect(JSON.parse(readFileSync(store.getAuthStatePath(), 'utf8')).cleared).toBe(true);
    expect(store.hasSessionState()).toBe(false);
  });

  it('is a no-op when there is no config directory', () => {
    store.clearSession();
    expect(() => store.clearSession()).not.toThrow();
  });
});

describe('session transactions', () => {
  it('preserves updates from separate MCP processes sharing the same credentials', async () => {
    store.writeTokenCache(sampleCache);
    const session = store.readTokenCache()!.sessionId!;
    const source = new URL('./session-store.ts', import.meta.url).href;
    const update = (resource: 'owa' | 'graph') => new Promise<void>((resolve, reject) => {
      const script = `const store = await import(${JSON.stringify(source)}); for (let i = 0; i < 20; i++) { if (!store.updateTokenCache(${JSON.stringify(session)}, { ${resource}Token: 'child-${resource}-' + i })) throw new Error('Session changed'); }`;
      const child = spawn(process.execPath, ['--import', 'tsx', '--input-type=module', '-e', script], {
        env: {
          ...process.env, HOME: osState.home, APPDATA: osState.home,
          MSOUTLOOK_ENCRYPTION_KEY: Buffer.alloc(32, 7).toString('base64'),
        },
        stdio: 'ignore',
      });
      child.once('error', reject);
      child.once('exit', code => code === 0 ? resolve() : reject(new Error(`Synthetic ${resource} writer failed`)));
    });
    await Promise.all([update('owa'), update('graph')]);
    expect(store.readTokenCache()).toMatchObject({
      owaToken: 'child-owa-19', graphToken: 'child-graph-19', sessionId: session,
    });
  }, 10_000);

  it('saves tokens and browser state together and rotates the session generation', () => {
    const generation = store.getSessionGeneration();
    const state = { cookies: [], origins: [] };
    expect(store.saveSession(generation, sampleCache, state)).toBe(true);
    expect(store.getSessionGeneration()).not.toBe(generation);
    expect(store.readTokenCache()).toMatchObject(sampleCache);
    expect(store.readSessionState()).toEqual(state);
  });

  it('rejects a pending browser result after logout, including an initial login', () => {
    const generation = store.getSessionGeneration();
    store.clearSession();
    expect(store.saveSession(generation, sampleCache, { cookies: [] })).toBe(false);
    expect(store.readTokenCache()).toBeNull();
    expect(store.readSessionState()).toBeNull();
  });

  it('merges resource updates without losing the other resource or browser state', () => {
    store.writeTokenCache(sampleCache);
    store.writeSessionState({ retained: true });
    const session = store.readTokenCache()!.sessionId!;
    store.updateTokenCache(session, { owaToken: 'fresh-owa', refreshToken: 'rotated' });
    store.updateTokenCache(session, { graphToken: 'fresh-graph' });
    expect(store.readTokenCache()).toMatchObject({
      owaToken: 'fresh-owa', graphToken: 'fresh-graph', refreshToken: 'rotated', sessionId: session,
    });
    expect(store.readSessionState()).toEqual({ retained: true });
  });

  it('rejects updates belonging to a previous account session', () => {
    store.writeTokenCache(sampleCache);
    const previous = store.readTokenCache()!.sessionId!;
    expect(store.saveSession(previous, { ...sampleCache, upn: 'another@example.test' }, {})).toBe(true);
    expect(store.updateTokenCache(previous, { owaToken: 'discarded' })).toBeNull();
    expect(store.readTokenCache()?.upn).toBe('another@example.test');
  });

  it('does not recreate cached credentials after they are cleared', () => {
    store.writeTokenCache(sampleCache);
    const previous = store.readTokenCache()!.sessionId!;
    store.clearTokenCache();
    expect(store.updateTokenCache(previous, { owaToken: 'discarded' })).toBeNull();
    expect(store.readTokenCache()).toBeNull();
  });

  it('defers resetting a profile that is still open while immediately invalidating credentials', () => {
    store.writeTokenCache(sampleCache);
    vi.mocked(isProfileInUse).mockReturnValue(true);
    store.clearSession();
    expect(store.requiresProfileReset()).toBe(true);
    expect(store.readTokenCache()).toBeNull();
  });

  it('refuses malformed token data without replacing a valid snapshot', () => {
    store.writeTokenCache(sampleCache);
    expect(() => store.writeTokenCache({ ...sampleCache, owaTokenExpiry: NaN })).toThrow('invalid token data');
    expect(() => store.saveSession(store.getSessionGeneration(), { ...sampleCache, refreshToken: '' }, {}))
      .toThrow('invalid token data');
    expect(store.readTokenCache()).toMatchObject(sampleCache);
  });
});

describe('storage recovery', () => {
  it('preserves legacy files if the secure key cannot be stored, then migrates when it becomes available', () => {
    store.clearSession();
    unlinkSync(store.getAuthStatePath());
    writeFileSync(store.getTokenCachePath(), JSON.stringify(sampleCache));
    vi.mocked(getStorageKey).mockImplementationOnce(() => { throw new Error('keyring locked'); });
    expect(store.readTokenCache()).toMatchObject(sampleCache);
    expect(existsSync(store.getTokenCachePath())).toBe(true);
    expect(existsSync(store.getAuthStatePath())).toBe(false);
    expect(store.readTokenCache()).toMatchObject(sampleCache);
    expect(existsSync(store.getTokenCachePath())).toBe(false);
    expect(existsSync(store.getAuthStatePath())).toBe(true);
  });

  it('does not overwrite an encrypted session when access to its key is temporarily unavailable', () => {
    store.writeTokenCache(sampleCache);
    const original = readFileSync(store.getAuthStatePath(), 'utf8');
    vi.mocked(getStorageKey).mockImplementationOnce(() => { throw new Error('keyring locked'); });
    expect(store.readTokenCache()).toBeNull();
    expect(readFileSync(store.getAuthStatePath(), 'utf8')).toBe(original);
    expect(store.readTokenCache()).toMatchObject(sampleCache);
  });

  it('rejects ciphertext tampering and preserves the file for recovery', () => {
    store.writeTokenCache(sampleCache);
    const envelope = JSON.parse(readFileSync(store.getAuthStatePath(), 'utf8'));
    envelope.tag = '00'.repeat(16);
    const corrupted = JSON.stringify(envelope);
    writeFileSync(store.getAuthStatePath(), corrupted);
    expect(store.readTokenCache()).toBeNull();
    expect(readFileSync(store.getAuthStatePath(), 'utf8')).toBe(corrupted);
  });
});

describe('getConfigDir platform branches', () => {
  const originalPlatform = process.platform;

  function setPlatform(p: string) {
    Object.defineProperty(process, 'platform', { value: p, configurable: true });
  }

  afterEach(() => {
    Object.defineProperty(process, 'platform', { value: originalPlatform, configurable: true });
    osState.throwHome = false;
    osState.throwUserInfo = false;
    vi.unstubAllEnvs();
    vi.resetModules();
  });

  it('uses APPDATA on win32 when set', async () => {
    setPlatform('win32');
    vi.stubEnv('APPDATA', '/tmp/appdata-test');
    vi.resetModules();
    const fresh = await import('./session-store.js');
    expect(fresh.getSessionStatePath()).toContain('appdata-test');
    expect(fresh.getSessionStatePath()).toContain('msoutlook-mcp-server');
  });

  it('falls back to home AppData on win32 without APPDATA', async () => {
    setPlatform('win32');
    vi.stubEnv('APPDATA', undefined as unknown as string);
    vi.resetModules();
    const fresh = await import('./session-store.js');
    expect(fresh.getSessionStatePath()).toContain('AppData');
    expect(fresh.getSessionStatePath()).toContain('Roaming');
  });

  it('falls back to cwd data dir when there is no home', async () => {
    setPlatform('linux');
    osState.throwHome = true;
    vi.resetModules();
    const fresh = await import('./session-store.js');
    expect(fresh.getSessionStatePath()).toContain('msoutlook-mcp-server-data');
  });

  it('migrates legacy encryption using CONFIG_DIR when userInfo was unavailable', async () => {
    setPlatform('linux');
    osState.throwUserInfo = true;
    osState.home = `/tmp/outlook-store-userinfo-${Date.now()}`;
    vi.resetModules();
    const fresh = await import('./session-store.js');
    fresh.clearSession();
    unlinkSync(fresh.getAuthStatePath());
    writeFileSync(fresh.getTokenCachePath(), legacyCache(fresh.CONFIG_DIR));
    expect(fresh.readTokenCache()).toMatchObject(sampleCache);
    fresh.clearSession();
  });
});

describe('getConfigDir win32 without home', () => {
  const originalPlatform = process.platform;

  afterEach(() => {
    Object.defineProperty(process, 'platform', { value: originalPlatform, configurable: true });
    osState.throwHome = false;
    vi.unstubAllEnvs();
    vi.resetModules();
  });

  it('uses the cwd data dir when win32 lacks APPDATA and home', async () => {
    Object.defineProperty(process, 'platform', { value: 'win32', configurable: true });
    vi.stubEnv('APPDATA', undefined as unknown as string);
    osState.throwHome = true;
    vi.resetModules();
    const fresh = await import('./session-store.js');
    expect(fresh.getSessionStatePath()).toContain('msoutlook-mcp-server-data');
  });
});
