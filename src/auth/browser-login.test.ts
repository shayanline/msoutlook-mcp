import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { chromium, type Browser, type BrowserContext } from 'playwright';
import * as fs from 'node:fs';
import { execFileSync, execSync } from 'node:child_process';
import { browserLogin, headedLogin, headlessLogin, headlessTokenRefresh } from './browser-login.js';
import {
  clearSession, hasSessionState, readSessionState, getSessionGeneration, saveSession, requiresProfileReset,
} from './session-store.js';
import { acquireProfileLock } from '../browser/profile-lock.js';
import { extractTokensFromLocalStorage, getOwaLocalStorage } from './token-extractor.js';
import { importMicrosoftCookies } from '../browser/cookie-import.js';
import { LOGIN_TIMEOUT_MS, OWA_URL } from '../constants.js';

vi.mock('playwright', () => ({
  chromium: { connectOverCDP: vi.fn(), launchPersistentContext: vi.fn() },
}));
vi.mock('node:fs', () => ({
  existsSync: vi.fn(), readdirSync: vi.fn(), readlinkSync: vi.fn(), unlinkSync: vi.fn(),
}));
vi.mock('node:child_process', () => ({ execFileSync: vi.fn(), execSync: vi.fn() }));
vi.mock('./session-store.js', () => ({
  getBrowserProfileDir: vi.fn(() => '/mcp/browser-profile'),
  hasSessionState: vi.fn(),
  readSessionState: vi.fn(),
  getSessionGeneration: vi.fn(),
  saveSession: vi.fn(),
  requiresProfileReset: vi.fn(),
  clearSession: vi.fn(),
}));
vi.mock('../browser/profile-lock.js', () => ({
  acquireProfileLock: vi.fn(), removeStaleProfileLock: vi.fn(),
}));
vi.mock('./token-extractor.js', () => ({
  extractTokensFromLocalStorage: vi.fn(), getOwaLocalStorage: vi.fn(),
}));
vi.mock('../browser/cookie-import.js', () => ({ importMicrosoftCookies: vi.fn() }));
vi.mock('../utils/logger.js', () => ({
  logger: { debug: vi.fn(), info: vi.fn(), warn: vi.fn(), error: vi.fn() },
}));

const platform = process.platform;
const localStorage = [{ name: 'outlook-access-token', value: 'test-cache-entry' }];
const cookies = [{
  name: 'msal.cache.encryption', value: 'test-cookie', domain: 'outlook.cloud.microsoft',
  path: '/', expires: -1, httpOnly: false, secure: true, sameSite: 'Lax' as const,
}];
const state = { cookies, origins: [{ origin: new URL(OWA_URL).origin, localStorage }] };

function makePage() {
  return {
    goto: vi.fn().mockResolvedValue(undefined),
    waitForFunction: vi.fn().mockResolvedValue(undefined),
    waitForTimeout: vi.fn().mockResolvedValue(undefined),
    evaluate: vi.fn().mockResolvedValue(localStorage),
    url: vi.fn().mockReturnValue(OWA_URL),
    mainFrame: vi.fn(),
    on: vi.fn(),
    off: vi.fn(),
    close: vi.fn().mockResolvedValue(undefined),
  };
}

function makeBrowser(userAgent = 'Chrome/154.0 Edg/154.0') {
  const page = makePage();
  const unrelatedPage = makePage();
  const context = {
    newPage: vi.fn().mockResolvedValue(page),
    pages: vi.fn().mockReturnValue([unrelatedPage]),
    cookies: vi.fn().mockResolvedValue(cookies),
    storageState: vi.fn().mockResolvedValue(state),
    clearCookies: vi.fn().mockResolvedValue(undefined),
    close: vi.fn().mockResolvedValue(undefined),
  };
  const session = {
    send: vi.fn().mockResolvedValue({ userAgent }),
    detach: vi.fn().mockResolvedValue(undefined),
  };
  const browser = {
    contexts: vi.fn().mockReturnValue([context]),
    newBrowserCDPSession: vi.fn().mockResolvedValue(session),
    close: vi.fn().mockResolvedValue(undefined),
  };
  return { browser, context, page, unrelatedPage, session };
}

let shared: ReturnType<typeof makeBrowser>;
let dedicatedPage: ReturnType<typeof makePage>;
let dedicated: {
  pages: ReturnType<typeof vi.fn>;
  newPage: ReturnType<typeof vi.fn>;
  storageState: ReturnType<typeof vi.fn>;
  setStorageState: ReturnType<typeof vi.fn>;
  clearCookies: ReturnType<typeof vi.fn>;
  close: ReturnType<typeof vi.fn>;
  on: ReturnType<typeof vi.fn>;
};

beforeEach(() => {
  vi.resetAllMocks();
  vi.mocked(getSessionGeneration).mockReturnValue('session-1');
  vi.mocked(saveSession).mockReturnValue(true);
  vi.mocked(acquireProfileLock).mockResolvedValue(vi.fn().mockResolvedValue(undefined));
  vi.stubEnv('MSOUTLOOK_BROWSER', 'msedge');
  vi.stubEnv('MSOUTLOOK_CDP_ENDPOINT', '');
  let now = 0;
  vi.spyOn(Date, 'now').mockImplementation(() => now += 10_000);
  shared = makeBrowser();
  dedicatedPage = makePage();
  dedicated = {
    pages: vi.fn().mockReturnValue([dedicatedPage]),
    newPage: vi.fn().mockResolvedValue(dedicatedPage),
    storageState: vi.fn().mockResolvedValue(state),
    setStorageState: vi.fn().mockResolvedValue(undefined),
    clearCookies: vi.fn().mockResolvedValue(undefined),
    close: vi.fn().mockResolvedValue(undefined),
    on: vi.fn(),
  };
  vi.mocked(chromium.connectOverCDP).mockRejectedValue(new Error('No debugging endpoint'));
  vi.mocked(chromium.launchPersistentContext).mockResolvedValue(dedicated as unknown as BrowserContext);
  vi.mocked(fs.existsSync).mockReturnValue(false);
  vi.mocked(getOwaLocalStorage).mockReturnValue(localStorage);
  vi.mocked(extractTokensFromLocalStorage).mockResolvedValue({
    owaToken: 'test-access-token',
    owaTokenExpiry: new Date('2030-01-01T00:00:00Z'),
    refreshToken: 'test-refresh-token',
    upn: 'sam@example.test',
  });
});

afterEach(() => {
  Object.defineProperty(process, 'platform', { value: platform });
  vi.restoreAllMocks();
  vi.unstubAllEnvs();
});

describe('existing browser login', () => {
  it('reuses the selected browser profile without touching existing tabs or cookies', async () => {
    vi.mocked(chromium.connectOverCDP).mockResolvedValue(shared.browser as unknown as Browser);

    await expect(browserLogin()).resolves.toEqual({
      upn: 'sam@example.test', method: 'existing-browser',
    });

    expect(chromium.connectOverCDP).toHaveBeenCalledExactlyOnceWith('msedge', {
      timeout: 10_000, noDefaults: true,
    });
    expect(shared.page.goto).toHaveBeenCalledWith(OWA_URL, {
      waitUntil: 'domcontentloaded', timeout: 30_000,
    });
    expect(shared.page.waitForFunction).toHaveBeenCalledWith(
      expect.any(Function), undefined, { timeout: LOGIN_TIMEOUT_MS },
    );
    expect(chromium.launchPersistentContext).not.toHaveBeenCalled();
    expect(importMicrosoftCookies).not.toHaveBeenCalled();
    expect(shared.unrelatedPage.goto).not.toHaveBeenCalled();
    expect(shared.unrelatedPage.close).not.toHaveBeenCalled();
    expect(shared.context.clearCookies).not.toHaveBeenCalled();
    expect(shared.context.close).not.toHaveBeenCalled();
    expect(shared.page.close).toHaveBeenCalledOnce();
    expect(shared.browser.close).toHaveBeenCalledOnce();
  });

  it('saves only the Outlook tab storage and relevant Microsoft cookies', async () => {
    vi.mocked(chromium.connectOverCDP).mockResolvedValue(shared.browser as unknown as Browser);

    await browserLogin();

    expect(shared.context.storageState).not.toHaveBeenCalled();
    expect(shared.context.cookies).toHaveBeenCalledWith([
      OWA_URL, 'https://login.microsoftonline.com', 'https://login.live.com', 'https://login.microsoft.com',
    ]);
    expect(extractTokensFromLocalStorage).toHaveBeenCalledWith(localStorage, cookies, new URL(OWA_URL).origin);
    expect(saveSession).toHaveBeenCalledExactlyOnceWith('session-1', expect.objectContaining({
      owaToken: 'test-access-token', upn: 'sam@example.test',
    }), state);
  });

  it('uses a configured endpoint without trying other browsers or ports', async () => {
    vi.stubEnv('MSOUTLOOK_CDP_ENDPOINT', 'http://127.0.0.1:9333');
    vi.mocked(chromium.connectOverCDP).mockResolvedValue(shared.browser as unknown as Browser);

    expect((await browserLogin())?.method).toBe('existing-browser');
    expect(chromium.connectOverCDP).toHaveBeenCalledExactlyOnceWith(
      'http://127.0.0.1:9333', expect.objectContaining({ noDefaults: true }),
    );
  });

  it('falls back without probing other ports when a configured endpoint is unavailable', async () => {
    vi.stubEnv('MSOUTLOOK_CDP_ENDPOINT', 'http://127.0.0.1:9333');

    expect((await browserLogin())?.method).toBe('headed-browser');
    expect(chromium.connectOverCDP).toHaveBeenCalledTimes(1);
  });

  it('tries the standard local port when channel discovery is unavailable', async () => {
    vi.mocked(chromium.connectOverCDP)
      .mockRejectedValueOnce(new Error('No DevToolsActivePort'))
      .mockResolvedValueOnce(shared.browser as unknown as Browser);

    expect((await browserLogin())?.method).toBe('existing-browser');
    expect(chromium.connectOverCDP).toHaveBeenNthCalledWith(
      2, 'http://127.0.0.1:9222', expect.any(Object),
    );
    expect(shared.session.send).toHaveBeenCalledWith('Browser.getVersion');
    expect(shared.session.detach).toHaveBeenCalledOnce();
  });

  it('tries the direct WebSocket when the browser does not expose HTTP discovery', async () => {
    vi.mocked(chromium.connectOverCDP)
      .mockRejectedValueOnce(new Error('No DevToolsActivePort'))
      .mockRejectedValueOnce(new Error('404'))
      .mockResolvedValueOnce(shared.browser as unknown as Browser);

    expect((await browserLogin())?.method).toBe('existing-browser');
    expect(chromium.connectOverCDP).toHaveBeenNthCalledWith(
      3, 'ws://127.0.0.1:9222/devtools/browser', expect.any(Object),
    );
  });

  it('does not use another browser found on the standard debugging port', async () => {
    const otherBrowser = makeBrowser('Chrome/154.0');
    vi.mocked(chromium.connectOverCDP)
      .mockRejectedValueOnce(new Error('No DevToolsActivePort'))
      .mockResolvedValueOnce(otherBrowser.browser as unknown as Browser)
      .mockResolvedValueOnce(shared.browser as unknown as Browser);

    expect((await browserLogin())?.method).toBe('existing-browser');
    expect(otherBrowser.context.newPage).not.toHaveBeenCalled();
    expect(otherBrowser.browser.close).toHaveBeenCalledOnce();
    expect(otherBrowser.session.detach).toHaveBeenCalledOnce();
  });

  it('accepts Chrome on the standard port when Chrome is selected', async () => {
    vi.stubEnv('MSOUTLOOK_BROWSER', 'chrome');
    shared.session.send.mockResolvedValue({ userAgent: 'Chrome/154.0' });
    vi.mocked(chromium.connectOverCDP)
      .mockRejectedValueOnce(new Error('No DevToolsActivePort'))
      .mockResolvedValueOnce(shared.browser as unknown as Browser);

    expect((await browserLogin())?.method).toBe('existing-browser');
    expect(shared.context.newPage).toHaveBeenCalledOnce();
  });

  it('disconnects when browser identity cannot be checked', async () => {
    shared.session.send.mockRejectedValue(new Error('Browser disconnected'));
    vi.mocked(chromium.connectOverCDP)
      .mockRejectedValueOnce(new Error('No DevToolsActivePort'))
      .mockResolvedValueOnce(shared.browser as unknown as Browser);

    expect((await browserLogin())?.method).toBe('headed-browser');
    expect(shared.browser.close).toHaveBeenCalledOnce();
    expect(shared.session.detach).toHaveBeenCalledOnce();
    expect(shared.context.newPage).not.toHaveBeenCalled();
  });

  it.each(['navigation', 'timeout', 'tokens', 'storage', 'context'] as const)('falls back and disconnects after %s failure', async failure => {
    vi.mocked(chromium.connectOverCDP).mockResolvedValue(shared.browser as unknown as Browser);
    if (failure === 'navigation') shared.page.goto.mockRejectedValue(new Error('Navigation failed'));
    if (failure === 'timeout') shared.page.waitForFunction.mockRejectedValue(new Error('Login timed out'));
    if (failure === 'tokens') vi.mocked(extractTokensFromLocalStorage).mockResolvedValueOnce(null);
    if (failure === 'storage') vi.mocked(getOwaLocalStorage).mockReturnValueOnce(null);
    if (failure === 'context') shared.browser.contexts.mockReturnValue([]);

    expect((await browserLogin())?.method).toBe('headed-browser');
    expect(shared.browser.close).toHaveBeenCalledOnce();
    expect(shared.context.close).not.toHaveBeenCalled();
    expect(shared.page.close).toHaveBeenCalledTimes(failure === 'context' ? 0 : 1);
    expect(chromium.launchPersistentContext).toHaveBeenCalledWith(
      '/mcp/browser-profile', expect.objectContaining({ headless: false, channel: 'msedge' }),
    );
  });

  it('keeps the existing interactive fallback when no debugging endpoint is available', async () => {
    expect((await browserLogin())?.method).toBe('headed-browser');
    expect(chromium.connectOverCDP).toHaveBeenCalledTimes(3);
    expect(importMicrosoftCookies).toHaveBeenCalledWith(dedicated, 'msedge');
    expect(dedicated.close).toHaveBeenCalledOnce();
  });

  it('restores a CDP session into a new private MCP profile for silent login', async () => {
    vi.mocked(hasSessionState).mockReturnValue(true);
    vi.mocked(readSessionState).mockReturnValue(state);

    expect((await browserLogin())?.method).toBe('headless-sso');
    expect(dedicated.setStorageState).toHaveBeenCalledWith(state);
    expect(chromium.launchPersistentContext).toHaveBeenCalledWith(
      '/mcp/browser-profile', expect.objectContaining({ headless: true }),
    );
  });

  it('restores the latest session even when an older MCP browser profile exists', async () => {
    vi.mocked(fs.existsSync).mockImplementation(file => file === '/mcp/browser-profile');
    vi.mocked(fs.readdirSync).mockReturnValue(['Default'] as never);
    vi.mocked(readSessionState).mockReturnValue(state);

    expect((await browserLogin())?.method).toBe('headless-sso');
    expect(dedicated.setStorageState).toHaveBeenCalledWith(state);
  });

  it('keeps forced login isolated from the normal browser profile', async () => {
    expect((await browserLogin(true))?.method).toBe('headed-browser');
    expect(clearSession).toHaveBeenCalledOnce();
    expect(chromium.connectOverCDP).not.toHaveBeenCalled();
    expect(dedicated.setStorageState).toHaveBeenCalledWith({ cookies: [], origins: [] });
    expect(shared.context.clearCookies).not.toHaveBeenCalled();
  });
});

describe('browser recovery safety', () => {
  it('honors the full interactive timeout after the initial silent attempt times out', async () => {
    dedicatedPage.waitForFunction.mockRejectedValueOnce(Object.assign(new Error('timeout'), { name: 'TimeoutError' }));
    expect((await headedLogin())?.method).toBe('headed-browser');
    expect(dedicatedPage.waitForFunction).toHaveBeenNthCalledWith(1, expect.any(Function), undefined, { timeout: 5_000 });
    expect(dedicatedPage.waitForFunction).toHaveBeenNthCalledWith(2, expect.any(Function), undefined, { timeout: LOGIN_TIMEOUT_MS });
  });

  it('allows a silent Microsoft sign in redirect to return successfully to Outlook', async () => {
    const frame = { url: vi.fn().mockReturnValue(OWA_URL) };
    dedicatedPage.mainFrame.mockReturnValue(frame);
    dedicatedPage.goto.mockImplementation(async () => {
      const navigation = dedicatedPage.on.mock.calls.find(call => call[0] === 'framenavigated')?.[1];
      frame.url.mockReturnValue('https://login.microsoftonline.com/authorize');
      navigation?.(frame);
      frame.url.mockReturnValue(OWA_URL);
      navigation?.(frame);
    });
    expect((await headlessLogin())?.method).toBe('headless-sso');
  });

  it('does not remove a live lock or relaunch after a profile conflict', async () => {
    const release = vi.fn().mockResolvedValue(undefined);
    vi.mocked(acquireProfileLock).mockResolvedValue(release);
    vi.mocked(chromium.launchPersistentContext).mockRejectedValue(new Error('ProcessSingleton: profile in use'));
    expect(await headedLogin()).toBeNull();
    expect(chromium.launchPersistentContext).toHaveBeenCalledOnce();
    expect(fs.unlinkSync).not.toHaveBeenCalled();
    expect(release).toHaveBeenCalledOnce();
  });

  it('does not save a browser result if its session generation has been invalidated', async () => {
    vi.mocked(saveSession).mockReturnValue(false);
    expect(await headlessLogin()).toBeNull();
    expect(saveSession).toHaveBeenCalledWith('session-1', expect.any(Object), state);
    expect(dedicated.close).toHaveBeenCalledOnce();
  });

  it('does not start a fresh fallback after logout cancels an existing browser login', async () => {
    vi.mocked(chromium.connectOverCDP).mockResolvedValue(shared.browser as unknown as Browser);
    shared.page.waitForFunction.mockImplementation(async () => {
      vi.mocked(getSessionGeneration).mockReturnValue('logged-out-session');
    });
    vi.mocked(saveSession).mockReturnValue(false);
    expect(await browserLogin()).toBeNull();
    expect(chromium.launchPersistentContext).not.toHaveBeenCalled();
    expect(saveSession).toHaveBeenCalledWith('session-1', expect.any(Object), expect.any(Object));
  });

  it('shares headless recovery instead of launching competing browsers', async () => {
    expect(await Promise.all([headlessTokenRefresh(), headlessTokenRefresh()])).toEqual([true, true]);
    expect(chromium.launchPersistentContext).toHaveBeenCalledOnce();
  });

  it('does not start headless recovery for a generation invalidated before the fallback began', async () => {
    expect(await headlessTokenRefresh('previous-session')).toBe(false);
    expect(chromium.launchPersistentContext).not.toHaveBeenCalled();
    expect(saveSession).not.toHaveBeenCalled();
  });

  it('does not silently reuse a profile whose logout reset is pending', async () => {
    vi.mocked(requiresProfileReset).mockReturnValue(true);
    expect(await headlessLogin()).toBeNull();
    expect(chromium.launchPersistentContext).not.toHaveBeenCalled();
    expect((await headedLogin())?.method).toBe('headed-browser');
    expect(dedicated.setStorageState).toHaveBeenCalledWith({ cookies: [], origins: [] });
  });
});

describe('default browser discovery', () => {
  it.each([
    ['darwin', 'com.microsoft.edgemac', 'msedge'],
    ['darwin', 'com.google.Chrome', 'chrome'],
    ['win32', 'ProgId    REG_SZ    ChromeHTML', 'chrome'],
    ['win32', 'ProgId    REG_SZ    MSEdgeHTM', 'msedge'],
    ['linux', 'microsoft-edge.desktop', 'msedge'],
    ['linux', 'google-chrome.desktop', 'chrome'],
    ['darwin', 'com.apple.Safari', 'chrome'],
  ])('uses the supported default browser on %s for %s', async (os, handler, channel) => {
    vi.stubEnv('MSOUTLOOK_BROWSER', '');
    Object.defineProperty(process, 'platform', { value: os });
    vi.mocked(execSync).mockReturnValue(JSON.stringify({
      LSHandlers: [{ LSHandlerURLScheme: 'https', LSHandlerRoleAll: handler }],
    }));
    vi.mocked(execFileSync).mockReturnValue(handler);
    vi.mocked(chromium.connectOverCDP).mockResolvedValue(shared.browser as unknown as Browser);

    expect((await browserLogin())?.method).toBe('existing-browser');
    expect(chromium.connectOverCDP).toHaveBeenCalledWith(channel, expect.any(Object));
  });

  it.each([
    ['darwin', 'chrome'],
    ['linux', 'chrome'],
    ['win32', 'msedge'],
  ])('keeps the platform fallback on %s when discovery fails', async (os, channel) => {
    vi.stubEnv('MSOUTLOOK_BROWSER', '');
    Object.defineProperty(process, 'platform', { value: os });
    vi.mocked(execSync).mockImplementation(() => { throw new Error('Discovery failed'); });
    vi.mocked(execFileSync).mockImplementation(() => { throw new Error('Discovery failed'); });
    vi.mocked(chromium.connectOverCDP).mockResolvedValue(shared.browser as unknown as Browser);

    expect((await browserLogin())?.method).toBe('existing-browser');
    expect(chromium.connectOverCDP).toHaveBeenCalledWith(channel, expect.any(Object));
  });
});
