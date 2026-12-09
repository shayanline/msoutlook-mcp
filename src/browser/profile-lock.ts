import { lstatSync, readlinkSync, unlinkSync, mkdirSync } from 'node:fs';
import { hostname } from 'node:os';
import { join, dirname } from 'node:path';
import lockfile from 'proper-lockfile';

function singletonOwner(profile: string): 'missing' | 'dead' | 'active' {
  const file = join(profile, 'SingletonLock');
  try {
    lstatSync(file);
  } catch (error) {
    return (error as NodeJS.ErrnoException).code === 'ENOENT' ? 'missing' : 'active';
  }
  try {
    const owner = readlinkSync(file).match(/^(.*)-(\d+)$/);
    if (!owner || owner[1] !== hostname()) return 'active';
    try {
      process.kill(Number(owner[2]), 0);
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code === 'ESRCH') return 'dead';
    }
  } catch { /* A lock whose owner cannot be identified must be preserved. */ }
  return 'active';
}

export function isProfileInUse(profile: string): boolean {
  return singletonOwner(profile) === 'active'
    || lockfile.checkSync(profile, { realpath: false, lockfilePath: `${profile}.mcp-lock`, stale: 120_000 });
}

export function removeStaleProfileLock(profile: string): void {
  if (singletonOwner(profile) === 'dead') unlinkSync(join(profile, 'SingletonLock'));
}

export async function acquireProfileLock(profile: string): Promise<() => Promise<void>> {
  mkdirSync(dirname(profile), { recursive: true, mode: 0o700 });
  return lockfile.lock(profile, {
    realpath: false, lockfilePath: `${profile}.mcp-lock`, stale: 120_000,
    retries: { retries: 5, factor: 1, minTimeout: 200, maxTimeout: 200 },
  });
}
