import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import {
  mkdtempSync, writeFileSync, readFileSync, renameSync, readdirSync, statSync, rmSync,
} from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { atomicWrite } from './atomic-file.js';

vi.mock('node:fs', async original => {
  const actual = await original<typeof import('node:fs')>();
  return { ...actual, renameSync: vi.fn(actual.renameSync), writeFileSync: vi.fn(actual.writeFileSync) };
});

let directory: string;
let file: string;

beforeEach(() => {
  vi.resetAllMocks();
  directory = mkdtempSync(join(tmpdir(), 'outlook-atomic-'));
  file = join(directory, 'credentials.json');
  writeFileSync(file, 'previous credentials');
});

afterEach(() => {
  rmSync(directory, { recursive: true, force: true });
});

describe('atomic credential writes', () => {
  it('replaces the destination with a private file and removes the temporary file', () => {
    atomicWrite(file, 'replacement credentials');
    expect(readFileSync(file, 'utf8')).toBe('replacement credentials');
    expect(readdirSync(directory)).toEqual(['credentials.json']);
    if (process.platform !== 'win32') expect(statSync(file).mode & 0o777).toBe(0o600);
  });

  it('preserves the previous file when the replacement cannot be renamed', () => {
    vi.mocked(renameSync).mockImplementationOnce(() => { throw new Error('rename failed'); });
    expect(() => atomicWrite(file, 'replacement')).toThrow('rename failed');
    expect(readFileSync(file, 'utf8')).toBe('previous credentials');
    expect(readdirSync(directory)).toEqual(['credentials.json']);
  });

  it('preserves the previous file and cleans up when writing fails', () => {
    vi.mocked(writeFileSync).mockImplementationOnce(() => { throw new Error('disk full'); });
    expect(() => atomicWrite(file, 'replacement')).toThrow('disk full');
    expect(readFileSync(file, 'utf8')).toBe('previous credentials');
    expect(readdirSync(directory)).toEqual(['credentials.json']);
  });
});
