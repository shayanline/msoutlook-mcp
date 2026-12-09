import { randomBytes } from 'node:crypto';
import { execFileSync } from 'node:child_process';
import { existsSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { atomicWrite } from '../utils/atomic-file.js';
import { logger } from '../utils/logger.js';

const SERVICE = 'msoutlook-mcp-server';
const ACCOUNT = 'storage-key-v2';
let cachedKey: Buffer | undefined;

function decodeKey(value: string): Buffer {
  const encoded = value.trim();
  const key = Buffer.from(encoded, 'base64');
  if (key.length !== 32 || key.toString('base64') !== encoded) {
    throw new Error('The configured credential storage key must contain 32 random bytes encoded as Base64.');
  }
  return key;
}

function run(command: string, args: string[], input?: string): string {
  return execFileSync(command, args, {
    input, encoding: 'utf8', timeout: 10_000, windowsHide: true, stdio: ['pipe', 'pipe', 'pipe'],
  }).trim();
}

function nativeKey(configDir: string, create: boolean): Buffer {
  if (process.platform === 'win32') {
    const file = join(configDir, 'storage-key.dpapi');
    const protect = !existsSync(file);
    if (protect && !create) throw new Error('The credential storage key is missing.');
    const operation = protect ? 'Protect' : 'Unprotect';
    const input = protect ? randomBytes(32).toString('base64') : readFileSync(file, 'utf8');
    const script = `Add-Type -AssemblyName System.Security; $data = [Convert]::FromBase64String([Console]::In.ReadToEnd().Trim()); [Convert]::ToBase64String([Security.Cryptography.ProtectedData]::${operation}($data, $null, [Security.Cryptography.DataProtectionScope]::CurrentUser))`;
    const output = run('powershell', ['-NoProfile', '-NonInteractive', '-Command', script], input);
    if (protect) {
      atomicWrite(file, output);
      return decodeKey(input);
    }
    return decodeKey(output);
  }

  const read = () => process.platform === 'darwin'
    ? run('security', ['find-generic-password', '-s', SERVICE, '-a', ACCOUNT, '-w'])
    : run('secret-tool', ['lookup', 'service', SERVICE, 'account', ACCOUNT]);
  let existing: string | undefined;
  try {
    existing = read();
  } catch (error) {
    const failure = error as { status?: number; stderr?: Buffer | string };
    const missing = process.platform === 'darwin' ? failure.status === 44
      : failure.status === 1 && !failure.stderr?.toString().trim();
    if (!create || !missing) throw error;
  }
  if (existing !== undefined) return decodeKey(existing);
  const key = randomBytes(32);
  const encoded = key.toString('base64');
  if (process.platform === 'darwin') {
    // Interactive input keeps the key out of process arguments.
    run('security', ['-i'], `add-generic-password -U -s "${SERVICE}" -a "${ACCOUNT}" -w "${encoded}"\n`);
  } else {
    run('secret-tool', ['store', '--label=Outlook MCP credential storage', 'service', SERVICE, 'account', ACCOUNT], encoded);
  }
  if (!decodeKey(read()).equals(key)) throw new Error('The credential storage key could not be verified.');
  return key;
}

export function getStorageKey(configDir: string, create = false): Buffer {
  if (cachedKey) return cachedKey;
  const configured = process.env.MSOUTLOOK_ENCRYPTION_KEY;
  if (configured) return cachedKey = decodeKey(configured);
  const localFile = join(configDir, 'storage-key.local');
  if (existsSync(localFile)) return cachedKey = decodeKey(readFileSync(localFile, 'utf8'));
  try {
    return cachedKey = nativeKey(configDir, create);
  } catch (error) {
    const unavailable = error !== null && typeof error === 'object'
      && ('code' in error || 'status' in error || 'signal' in error);
    if (!create || !unavailable) {
      throw new Error('Secure credential storage is unavailable. Unlock the OS credential store, install secret-tool on Linux, or configure MSOUTLOOK_ENCRYPTION_KEY through a secret manager.');
    }
    const key = randomBytes(32);
    atomicWrite(localFile, key.toString('base64'));
    logger.warn('The OS credential store is unavailable. Using a random key in a private local file. Protect the entire configuration directory, since a copy of it includes the key.');
    return cachedKey = key;
  }
}
