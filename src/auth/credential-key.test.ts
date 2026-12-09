import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { execFileSync } from 'node:child_process';
import { existsSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { atomicWrite } from '../utils/atomic-file.js';

vi.mock('node:child_process', () => ({ execFileSync: vi.fn() }));
vi.mock('node:fs', () => ({ existsSync: vi.fn(), readFileSync: vi.fn() }));
vi.mock('../utils/atomic-file.js', () => ({ atomicWrite: vi.fn() }));
vi.mock('../utils/logger.js', () => ({ logger: { warn: vi.fn() } }));
vi.mock('node:crypto', async original => ({
  ...await original<typeof import('node:crypto')>(),
  randomBytes: (size: number) => Buffer.alloc(size, 7),
}));

const platform = process.platform;
const fixtureKey = Buffer.alloc(32, 7);
const encoded = fixtureKey.toString('base64');
const encrypted = Buffer.from('synthetic DPAPI output').toString('base64');
const command = vi.mocked(execFileSync);

async function provider(os: string) {
  Object.defineProperty(process, 'platform', { value: os });
  return (await import('./credential-key.js')).getStorageKey;
}

beforeEach(() => {
  vi.resetModules();
  vi.resetAllMocks();
  vi.stubEnv('MSOUTLOOK_ENCRYPTION_KEY', '');
});

afterEach(() => {
  Object.defineProperty(process, 'platform', { value: platform });
  vi.unstubAllEnvs();
});

describe('configured storage key', () => {
  it('uses a secret manager supplied key without invoking native commands', async () => {
    vi.stubEnv('MSOUTLOOK_ENCRYPTION_KEY', encoded);
    const getKey = await provider('linux');
    expect(getKey('/fixture')).toEqual(fixtureKey);
    expect(getKey('/fixture')).toEqual(fixtureKey);
    expect(command).not.toHaveBeenCalled();
  });

  it.each(['invalid', Buffer.alloc(16).toString('base64')])('rejects invalid key material without exposing it', async value => {
    vi.stubEnv('MSOUTLOOK_ENCRYPTION_KEY', value);
    const getKey = await provider('linux');
    expect(() => getKey('/fixture')).toThrow('32 random bytes');
    expect(command).not.toHaveBeenCalled();
  });
});

describe('macOS Keychain', () => {
  it('reads an existing key once and caches it in memory', async () => {
    command.mockReturnValue(encoded);
    const getKey = await provider('darwin');
    expect(getKey('/fixture')).toEqual(fixtureKey);
    expect(getKey('/fixture')).toEqual(fixtureKey);
    expect(command).toHaveBeenCalledOnce();
  });

  it('creates a missing key through stdin and verifies it before use', async () => {
    command.mockImplementationOnce(() => { throw { status: 44 }; })
      .mockReturnValueOnce('').mockReturnValueOnce(encoded);
    const getKey = await provider('darwin');
    expect(getKey('/fixture', true)).toEqual(fixtureKey);
    expect(command.mock.calls[1][1]).toEqual(['-i']);
    expect(command.mock.calls[1][2]).toMatchObject({ input: expect.stringContaining('add-generic-password') });
    expect(JSON.stringify(command.mock.calls.map(call => call[1]))).not.toContain(encoded);
  });

  it('does not replace a key when reading an existing session and access is denied', async () => {
    command.mockImplementation(() => { throw { status: 36 }; });
    const getKey = await provider('darwin');
    expect(() => getKey('/fixture')).toThrow('Secure credential storage is unavailable');
    expect(atomicWrite).not.toHaveBeenCalled();
    expect(command).toHaveBeenCalledOnce();
  });

  it('does not replace malformed existing key material', async () => {
    command.mockReturnValue('malformed existing key');
    const getKey = await provider('darwin');
    expect(() => getKey('/fixture', true)).toThrow('Secure credential storage is unavailable');
    expect(command).toHaveBeenCalledOnce();
  });

  it('rejects a key that could not be verified after creation', async () => {
    command.mockImplementationOnce(() => { throw { status: 44 }; })
      .mockReturnValueOnce('').mockReturnValueOnce(Buffer.alloc(32, 8).toString('base64'));
    const getKey = await provider('darwin');
    expect(() => getKey('/fixture', true)).toThrow('Secure credential storage is unavailable');
  });
});

describe('Linux secret service', () => {
  it('reads an existing key', async () => {
    command.mockReturnValue(encoded);
    const getKey = await provider('linux');
    expect(getKey('/fixture')).toEqual(fixtureKey);
    expect(command.mock.calls[0][0]).toBe('secret-tool');
  });

  it('creates a missing key through stdin and verifies the stored value', async () => {
    command.mockImplementationOnce(() => { throw { status: 1, stderr: '' }; })
      .mockReturnValueOnce('').mockReturnValueOnce(encoded);
    const getKey = await provider('linux');
    expect(getKey('/fixture', true)).toEqual(fixtureKey);
    expect(command.mock.calls[1][1]?.[0]).toBe('store');
    expect(command.mock.calls[1][2]).toMatchObject({ input: encoded });
    expect(JSON.stringify(command.mock.calls.map(call => call[1]))).not.toContain(encoded);
  });

  it('does not overwrite a key when the secret service cannot be contacted', async () => {
    command.mockImplementation(() => { throw { status: 1, stderr: 'D-Bus unavailable' }; });
    const getKey = await provider('linux');
    expect(() => getKey('/fixture')).toThrow('Secure credential storage is unavailable');
    expect(command).toHaveBeenCalledOnce();
  });
});

describe('Windows DPAPI', () => {
  it('unprotects an existing key for the current OS user', async () => {
    vi.mocked(existsSync).mockImplementation(file => String(file).endsWith('storage-key.dpapi'));
    vi.mocked(readFileSync).mockReturnValue(encrypted);
    command.mockReturnValue(encoded);
    const getKey = await provider('win32');
    expect(getKey('/fixture')).toEqual(fixtureKey);
    expect(command.mock.calls[0][1]?.join(' ')).toContain('::Unprotect');
    expect(command.mock.calls[0][2]).toMatchObject({ input: encrypted, windowsHide: true });
    expect(atomicWrite).not.toHaveBeenCalled();
  });

  it('saves only DPAPI protected material when creating a key', async () => {
    vi.mocked(existsSync).mockReturnValue(false);
    command.mockReturnValue(encrypted);
    const getKey = await provider('win32');
    expect(getKey('/fixture', true)).toEqual(fixtureKey);
    expect(command.mock.calls[0][1]?.join(' ')).toContain('::Protect');
    expect(atomicWrite).toHaveBeenCalledWith(join('/fixture', 'storage-key.dpapi'), encrypted);
  });

  it('does not create a replacement key when reading an existing encrypted session', async () => {
    vi.mocked(existsSync).mockReturnValue(false);
    const getKey = await provider('win32');
    expect(() => getKey('/fixture')).toThrow('Secure credential storage is unavailable');
    expect(command).not.toHaveBeenCalled();
    expect(atomicWrite).not.toHaveBeenCalled();
  });
});

describe('private local key fallback', () => {
  it.each(['darwin', 'linux', 'win32'])('preserves new login support without a working native store on %s', async os => {
    command.mockImplementation(() => { throw Object.assign(new Error('command unavailable'), { code: 'ENOENT' }); });
    const getKey = await provider(os);
    expect(getKey('/fixture', true)).toEqual(fixtureKey);
    expect(atomicWrite).toHaveBeenCalledWith(join('/fixture', 'storage-key.local'), encoded);
  });

  it('reuses the local key when a native store later becomes available', async () => {
    vi.mocked(existsSync).mockImplementation(file => String(file).endsWith('storage-key.local'));
    vi.mocked(readFileSync).mockReturnValue(encoded);
    const getKey = await provider('linux');
    expect(getKey('/fixture')).toEqual(fixtureKey);
    expect(command).not.toHaveBeenCalled();
    expect(atomicWrite).not.toHaveBeenCalled();
  });

  it('does not replace a malformed local key', async () => {
    vi.mocked(existsSync).mockImplementation(file => String(file).endsWith('storage-key.local'));
    vi.mocked(readFileSync).mockReturnValue('malformed key');
    const getKey = await provider('linux');
    expect(() => getKey('/fixture', true)).toThrow('32 random bytes');
    expect(command).not.toHaveBeenCalled();
    expect(atomicWrite).not.toHaveBeenCalled();
  });

  it('does not accept a fallback key that could not be saved', async () => {
    command.mockImplementation(() => { throw { status: 1, stderr: 'D-Bus unavailable' }; });
    vi.mocked(atomicWrite).mockImplementationOnce(() => { throw new Error('read only directory'); });
    const getKey = await provider('linux');
    expect(() => getKey('/fixture', true)).toThrow('read only directory');
  });
});
