import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { mkdtempSync, mkdirSync, symlinkSync, lstatSync, rmSync, writeFileSync } from 'node:fs';
import { hostname, tmpdir } from 'node:os';
import { join } from 'node:path';
import { acquireProfileLock, isProfileInUse, removeStaleProfileLock } from './profile-lock.js';

let directory: string;
let profile: string;
let singleton: string;
const unixTest = it.skipIf(process.platform === 'win32');

beforeEach(() => {
  directory = mkdtempSync(join(tmpdir(), 'outlook-profile-lock-'));
  profile = join(directory, 'browser-profile');
  singleton = join(profile, 'SingletonLock');
  mkdirSync(profile);
  vi.spyOn(process, 'kill').mockReturnValue(true);
});

afterEach(() => {
  vi.restoreAllMocks();
  rmSync(directory, { recursive: true, force: true });
});

describe('Chromium profile locks', () => {
  unixTest('preserves a live lock even when its symlink target does not exist', () => {
    symlinkSync(`${hostname()}-${process.pid}`, singleton);
    removeStaleProfileLock(profile);
    expect(lstatSync(singleton).isSymbolicLink()).toBe(true);
    expect(isProfileInUse(profile)).toBe(true);
  });

  unixTest('removes only a lock whose local owner is known to have exited', () => {
    symlinkSync(`${hostname()}-12345`, singleton);
    vi.mocked(process.kill).mockImplementation(() => { throw Object.assign(new Error('exited'), { code: 'ESRCH' }); });
    removeStaleProfileLock(profile);
    expect(() => lstatSync(singleton)).toThrow();
    expect(isProfileInUse(profile)).toBe(false);
  });

  unixTest('preserves a lock when permission prevents checking its owner', () => {
    symlinkSync(`${hostname()}-12345`, singleton);
    vi.mocked(process.kill).mockImplementation(() => { throw Object.assign(new Error('denied'), { code: 'EPERM' }); });
    removeStaleProfileLock(profile);
    expect(isProfileInUse(profile)).toBe(true);
  });

  unixTest('preserves locks owned by another host', () => {
    symlinkSync(`another-host-${process.pid}`, singleton);
    removeStaleProfileLock(profile);
    expect(isProfileInUse(profile)).toBe(true);
    expect(process.kill).not.toHaveBeenCalled();
  });

  it('preserves locks whose owner cannot be identified', () => {
    writeFileSync(singleton, 'unknown lock');
    removeStaleProfileLock(profile);
    expect(isProfileInUse(profile)).toBe(true);
  });

  it('tolerates a missing lock', () => {
    expect(() => removeStaleProfileLock(profile)).not.toThrow();
    expect(isProfileInUse(profile)).toBe(false);
  });
});

describe('MCP profile ownership', () => {
  it('prevents competing launches until the context owner releases the profile', async () => {
    const release = await acquireProfileLock(profile);
    try {
      expect(isProfileInUse(profile)).toBe(true);
      await expect(acquireProfileLock(profile)).rejects.toMatchObject({ code: 'ELOCKED' });
    } finally {
      await release();
    }
    expect(isProfileInUse(profile)).toBe(false);
    const releaseNext = await acquireProfileLock(profile);
    await releaseNext();
  });
});
