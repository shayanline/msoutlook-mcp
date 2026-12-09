/**
 * Playwright-based browser login flow for Outlook Web App.
 *
 * Ported closely from msteams-mcp's browser auth approach:
 * - Uses the supported system default browser when available
 * - Reuses a running browser profile over CDP when available
 * - Imports Microsoft SSO cookies from the user's real browser profile,
 *   enabling silent authentication without typing credentials
 * - Uses the saved MCP profile when a running browser is unavailable
 * - Handles stale SingletonLock files from crashed sessions
 */

import { chromium, type Browser, type BrowserContext, type Page } from 'playwright';
import * as fs from 'node:fs';
import * as path from 'node:path';
import { execFileSync, execSync } from 'node:child_process';
import { logger } from '../utils/logger.js';
import { OWA_URL, LOGIN_TIMEOUT_MS } from '../constants.js';
import {
  getBrowserProfileDir,
  hasSessionState,
  readSessionState,
  getSessionGeneration,
  saveSession,
  requiresProfileReset,
  clearSession,
  type TokenCache,
} from './session-store.js';
import { extractTokensFromLocalStorage, getOwaLocalStorage } from './token-extractor.js';
import { importMicrosoftCookies } from '../browser/cookie-import.js';
import { acquireProfileLock, removeStaleProfileLock } from '../browser/profile-lock.js';

// ─────────────────────────────────────────────────────────────────────────────
// Browser channel
// ─────────────────────────────────────────────────────────────────────────────

/** Microsoft login hosts whose cookies can restore the Outlook session. */
const LOGIN_DOMAINS = [
  'login.microsoftonline.com',
  'login.live.com',
  'login.microsoft.com',
];

/**
 * Predicate evaluated INSIDE the browser. Returns true once an OWA-scoped MSAL
 * access token is present in localStorage. This is the real signal that auth
 * has completed — we deliberately do NOT check the `olk-isauthed` flag, whose
 * value is "1" (not "true") and varies, while this token check is what the
 * token extractor itself relies on.
 */
function owaAccessTokenPresent(): boolean {
  return Object.keys(localStorage).some(
    k => k.includes('accesstoken') && k.includes('outlook.office.com'),
  );
}

/**
 * Determine the Playwright channel to use.
 *
 * Priority:
 * 1. MSOUTLOOK_BROWSER env var (explicit override)
 * 2. System default browser (Chrome or Edge)
 * 3. Platform fallback: Chrome on macOS/Linux, Edge on Windows
 */
function getBrowserChannel(): string {
  const override = process.env.MSOUTLOOK_BROWSER?.trim().toLowerCase();
  if (override && override !== 'chromium' && override !== 'bundled') return override;

  if (process.platform === 'darwin') {
    const detected = getMacOSDefaultBrowser();
    if (detected) {
      logger.debug(`macOS default browser detected: ${detected}`);
      return detected;
    }
    return 'chrome'; // macOS fallback (same as msteams-mcp)
  }

  try {
    const browser = process.platform === 'win32'
      ? execFileSync('reg', [
        'query',
        'HKCU\\Software\\Microsoft\\Windows\\Shell\\Associations\\UrlAssociations\\https\\UserChoice',
        '/v', 'ProgId',
      ], { encoding: 'utf8', timeout: 3000 })
      : execFileSync('xdg-settings', ['get', 'default-web-browser'], { encoding: 'utf8', timeout: 3000 });
    if (/edge/i.test(browser)) return 'msedge';
    if (/chrome/i.test(browser)) return 'chrome';
  } catch {
    // Keep the platform fallback when the default browser cannot be detected.
  }

  return process.platform === 'win32' ? 'msedge' : 'chrome';
}

/**
 * Detect the macOS default browser by reading the LaunchServices plist.
 * Returns a Playwright channel name or undefined if unrecognised.
 */
function getMacOSDefaultBrowser(): string | undefined {
  try {
    const plistPath = path.join(
      process.env.HOME ?? '',
      'Library/Preferences/com.apple.LaunchServices/com.apple.launchservices.secure.plist',
    );
    const json = execSync(`plutil -convert json -o - "${plistPath}"`, {
      encoding: 'utf8',
      timeout: 3000,
    });
    const data = JSON.parse(json) as { LSHandlers?: Array<{ LSHandlerURLScheme?: string; LSHandlerRoleAll?: string }> };
    const handlers = data.LSHandlers ?? [];
    const httpsHandler = handlers.find(h => h.LSHandlerURLScheme === 'https');
    const bundleId = (httpsHandler?.LSHandlerRoleAll ?? '').toLowerCase();

    if (bundleId.includes('microsoft.edgemac') || bundleId.includes('edge')) return 'msedge';
    if (bundleId.includes('google.chrome') || bundleId.includes('chrome')) return 'chrome';
    // Firefox and Safari don't have Playwright channels — fall through to platform default
    return undefined;
  } catch {
    return undefined;
  }
}

// ─────────────────────────────────────────────────────────────────────────────
// SingletonLock cleanup (same as msteams-mcp)
// ─────────────────────────────────────────────────────────────────────────────

function cleanupStaleSingletonLock(profileDir: string): void {
  removeStaleProfileLock(profileDir);
}

// ─────────────────────────────────────────────────────────────────────────────
// Shared helpers
// ─────────────────────────────────────────────────────────────────────────────

function hasSavedBrowserProfile(): boolean {
  const dir = getBrowserProfileDir();
  return fs.existsSync(dir) && fs.readdirSync(dir).length > 0;
}

async function extractAndCacheTokens(context: BrowserContext, generation: string, page?: Page): Promise<string | null> {
  // A shared browser can contain unrelated accounts and sites. Save only this
  // Outlook tab and the Microsoft cookies needed to restore its session.
  const state = page ? {
    cookies: await context.cookies([page.url(), ...LOGIN_DOMAINS.map(domain => `https://${domain}`)]),
    origins: [{
      origin: new URL(page.url()).origin,
      localStorage: await page.evaluate(() =>
        Object.entries(localStorage).map(([name, value]) => ({ name, value })),
      ),
    }],
  } : await context.storageState();
  const ls = getOwaLocalStorage(state);
  if (!ls) {
    logger.debug('Could not find Outlook origin in session state');
    return null;
  }

  // Pass cookies so MSAL v4 encrypted localStorage entries can be decrypted
  // via the msal.cache.encryption session cookie.
  const origin = state.origins.find(item => item.localStorage === ls)?.origin;
  const tokens = await extractTokensFromLocalStorage(ls, state.cookies, origin);
  if (!tokens) {
    logger.debug('Could not extract OWA tokens from localStorage');
    return null;
  }

  const cache: TokenCache = {
    owaToken: tokens.owaToken,
    owaTokenExpiry: tokens.owaTokenExpiry.getTime(),
    graphToken: tokens.graphToken,
    graphTokenExpiry: tokens.graphTokenExpiry?.getTime(),
    refreshToken: tokens.refreshToken,
    tenantId: tokens.tenantId,
    upn: tokens.upn,
    extractedAt: Date.now(),
  };
  if (!saveSession(generation, cache, state)) return null;
  return tokens.upn ?? 'unknown';
}

async function connectToExistingBrowser(channel: string): Promise<Browser | null> {
  const configuredEndpoint = process.env.MSOUTLOOK_CDP_ENDPOINT?.trim();
  const endpoints = configuredEndpoint ? [configuredEndpoint] : [
    channel,
    'http://127.0.0.1:9222',
    'ws://127.0.0.1:9222/devtools/browser',
  ];

  for (const endpoint of endpoints) {
    let browser: Browser | null = null;
    try {
      browser = await chromium.connectOverCDP(endpoint, { timeout: 10_000, noDefaults: true });
      if (!configuredEndpoint && endpoint !== channel) {
        const session = await browser.newBrowserCDPSession();
        try {
          const { userAgent } = await session.send('Browser.getVersion');
          const matches = channel === 'msedge'
            ? userAgent.includes('Edg/')
            : channel === 'chrome' && userAgent.includes('Chrome/') && !userAgent.includes('Edg/');
          if (!matches) {
            await browser.close();
            continue;
          }
        } finally {
          await session.detach().catch(() => {});
        }
      }
      return browser;
    } catch {
      // A missing port or denied connection must not prevent normal login.
      await browser?.close().catch(() => {});
    }
  }
  return null;
}

async function existingBrowserLogin(generation: string): Promise<LoginResult | null> {
  const browser = await connectToExistingBrowser(getBrowserChannel());
  if (!browser) return null;
  let page: Page | null = null;

  try {
    const context = browser.contexts()[0];
    if (!context) return null;

    logger.info('Using your running browser profile for Outlook login. Approve the connection if prompted.');
    page = await context.newPage();
    await page.goto(OWA_URL, { waitUntil: 'domcontentloaded', timeout: 30_000 });
    await page.waitForFunction(owaAccessTokenPresent, undefined, { timeout: LOGIN_TIMEOUT_MS });
    const upn = await extractAndCacheTokens(context, generation, page);
    return upn ? { upn, method: 'existing-browser' } : null;
  } catch {
    logger.debug('Existing browser login unavailable. Using the saved MCP browser profile.');
    return null;
  } finally {
    await page?.close().catch(() => {});
    // For a CDP connection, Browser.close disconnects without closing the
    // user's browser. Never close its shared context.
    await browser.close().catch(() => {});
  }
}

/**
 * Hold an application lock for the context lifetime. Chromium remains the
 * authority on whether its own profile lock permits the launch.
 */
async function launchContext(profileDir: string, headless: boolean, channel: string): Promise<BrowserContext> {
  const release = await acquireProfileLock(profileDir);
  try {
    cleanupStaleSingletonLock(profileDir);
    const context = await chromium.launchPersistentContext(profileDir, {
      headless, channel, viewport: { width: 1280, height: 800 }, acceptDownloads: false,
    });
    context.on('close', () => { void release().catch(() => {}); });
    return context;
  } catch (error) {
    await release();
    throw error;
  }
}

/**
 * Allow normal Microsoft redirects while waiting for an Outlook token.
 */
async function waitForOwaAuth(context: BrowserContext, timeoutMs: number): Promise<boolean> {
  const page = context.pages()[0] ?? await context.newPage();
  try {
    await page.goto(OWA_URL, { waitUntil: 'domcontentloaded', timeout: 30_000 });
    await page.waitForFunction(owaAccessTokenPresent, undefined, { timeout: timeoutMs });
    return true;
  } catch (error) {
    if (error instanceof Error && error.name === 'TimeoutError') return false;
    throw error;
  }
}

// ─────────────────────────────────────────────────────────────────────────────
// MSAL token polling (mirrors msteams-mcp waitForTokenRefresh)
// ─────────────────────────────────────────────────────────────────────────────

/**
 * When the browser session is valid (no login redirect) but MSAL tokens are
 * still being acquired, poll localStorage in-browser until tokens appear.
 * This is the case where session cookies are alive but the hour-long access
 * token has expired — OWA JS silently acquires new ones.
 *
 * Polls in-browser to avoid deserialising the full session state on every
 * check. Returns the UPN once tokens are available.
 */
async function waitForMsalTokens(
  context: BrowserContext,
  timeoutMs = 20_000,
): Promise<boolean> {
  const page = context.pages()[0];
  if (!page) return false;

  logger.debug('Waiting for MSAL to acquire tokens...');
  const interval = 1_000;
  const deadline = Date.now() + timeoutMs;

  while (Date.now() < deadline) {
    const ready = await page.evaluate(owaAccessTokenPresent).catch(() => false);

    if (ready) {
      logger.debug(`MSAL tokens appeared after ${Math.round((Date.now() - (deadline - timeoutMs)) / 1000)}s`);
      return true;
    }
    await page.waitForTimeout(interval);
  }

  logger.debug('MSAL token wait timed out');
  return false;
}

// ─────────────────────────────────────────────────────────────────────────────
// Headless login (primary)
// ─────────────────────────────────────────────────────────────────────────────

export async function headlessLogin(expectedGeneration?: string): Promise<LoginResult | null> {
  logger.debug('Attempting headless (silent) login...');
  if (requiresProfileReset()) return null;

  const generation = expectedGeneration ?? getSessionGeneration();
  const profileDir = getBrowserProfileDir();
  const channel = getBrowserChannel();
  const savedState = readSessionState();
  let context: BrowserContext | null = null;

  try {
    context = await launchContext(profileDir, true, channel);
    if (savedState) {
      await context.setStorageState(savedState as Awaited<ReturnType<BrowserContext['storageState']>>);
    }

    const authenticated = await waitForOwaAuth(context, 30_000);
    if (!authenticated) {
      logger.debug('Headless authentication did not complete within the timeout');
      return null;
    }

    // Session is valid. Check if MSAL tokens are already there, or wait
    // up to 20s for OWA JS to silently acquire them (mirrors msteams-mcp).
    const tokensReady = await waitForMsalTokens(context, 20_000);
    if (!tokensReady) {
      logger.debug('Headless: MSAL tokens did not appear — falling back to headed login');
      return null;
    }

    const upn = await extractAndCacheTokens(context, generation);
    if (!upn) return null;
    logger.info(`Headless login succeeded (${upn})`);
    return { upn, method: 'headless-sso' };
  } catch (err) {
    logger.debug('Headless login failed', err instanceof Error ? err.message : String(err));
    return null;
  } finally {
    await context?.close().catch(() => {});
  }
}

// ─────────────────────────────────────────────────────────────────────────────
// Headed login (fallback)
// ─────────────────────────────────────────────────────────────────────────────

/** Inject a visible progress overlay into the page (mirrors msteams-mcp). Failures are silently ignored — purely cosmetic. */
async function showOverlay(page: import('playwright').Page, phase: 'pending' | 'saving' | 'done' | 'error'): Promise<void> {
  const phases = {
    pending: { icon: '⋯', title: "You're signed in!", detail: 'Setting up your Outlook connection...',  bg: '#5b5fc7' },
    saving:  { icon: '⋯', title: 'Saving your session...',   detail: "So you won't need to log in again.", bg: '#5b5fc7' },
    done:    { icon: '✓', title: 'All done!',                 detail: 'This window will close automatically.', bg: '#107c10' },
    error:   { icon: '✕', title: 'Something went wrong',      detail: 'Please try again.',                 bg: '#c42b1c' },
  };
  const p = phases[phase];
  try {
    await page.evaluate(({ icon, title, detail, bg }) => {
      const existing = document.getElementById('msoutlook-mcp-overlay');
      if (existing) existing.remove();
      const overlay = document.createElement('div');
      overlay.id = 'msoutlook-mcp-overlay';
      Object.assign(overlay.style, { position: 'fixed', inset: '0', background: 'rgba(0,0,0,.65)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: '999999', fontFamily: "'Segoe UI',system-ui,sans-serif" });
      overlay.innerHTML = `<div style="background:white;border-radius:12px;padding:40px 48px;max-width:420px;text-align:center;box-shadow:0 8px 32px rgba(0,0,0,.3)"><div style="width:64px;height:64px;border-radius:50%;background:${bg};color:white;font-size:32px;display:flex;align-items:center;justify-content:center;margin:0 auto 24px">${icon}</div><h2 style="margin:0 0 12px;font-size:20px;font-weight:600;color:#242424">${title}</h2><p style="margin:0;font-size:14px;color:#616161;line-height:1.5">${detail}</p></div>`;
      document.body.appendChild(overlay);
    }, p);
  } catch { /* cosmetic — ignore */ }
}

export async function headedLogin(clearCookiesFirst = false, expectedGeneration?: string): Promise<LoginResult | null> {
  logger.info('Opening browser for interactive login...');

  const generation = expectedGeneration ?? getSessionGeneration();
  const profileDir = getBrowserProfileDir();
  const channel = getBrowserChannel();
  let context: BrowserContext | null = null;
  let browserClosed = false;

  try {
    context = await launchContext(profileDir, false, channel);
    context.on('close', () => { browserClosed = true; });

    // For force_new: clear browser cookies before importing fresh ones
    if (clearCookiesFirst || requiresProfileReset()) {
      await context.setStorageState({ cookies: [], origins: [] });
      logger.debug('Browser cookies cleared for force_new login');
    }

    // Import Microsoft SSO cookies from the user's real browser — enables
    // instant silent sign-in without typing credentials (same as msteams-mcp).
    await importMicrosoftCookies(context, channel);

    const authenticated = await waitForOwaAuth(context, 5_000);
    const page = context.pages()[0];

    if (!authenticated) {
      // Allow time for manual sign in or MFA after the silent attempt.
      logger.info('Waiting for you to complete sign-in in the browser...');
      if (page) {
        await page.waitForFunction(owaAccessTokenPresent, undefined, { timeout: LOGIN_TIMEOUT_MS });
      }
    }

    // Session authenticated — show progress overlay while we save
    if (page) {
      await showOverlay(page, 'pending');
      await page.waitForTimeout(800);
      await showOverlay(page, 'saving');
    }

    const upn = await extractAndCacheTokens(context, generation);
    if (!upn) {
      if (page) await showOverlay(page, 'error');
      return null;
    }

    if (page) {
      await showOverlay(page, 'done');
      await page.waitForTimeout(1200); // let user read "All done!"
    }

    logger.info(`Headed login succeeded (${upn}). Browser closing.`);
    return { upn, method: 'headed-browser' };
  } catch (err) {
    if (browserClosed) {
      logger.error('Login aborted — browser was closed before authentication completed.');
    } else {
      logger.error('Headed login failed', err instanceof Error ? err.message : String(err));
    }
    return null;
  } finally {
    if (context && !browserClosed) {
      await context.close().catch(() => {});
    }
  }
}

// ─────────────────────────────────────────────────────────────────────────────
// Result type
// ─────────────────────────────────────────────────────────────────────────────

export interface LoginResult {
  upn: string;
  /** How authentication was completed. */
  method: 'token-cache' | 'existing-browser' | 'headless-sso' | 'headed-browser';
}

// ─────────────────────────────────────────────────────────────────────────────
// Main entry point
// ─────────────────────────────────────────────────────────────────────────────

/**
 * Login to Outlook Web.
 *
 * @param forceNew - When true, clear the saved session and force a full
 *   re-authentication (mirrors msteams-mcp's `forceNew` option).
 */
export async function browserLogin(forceNew = false, expectedGeneration?: string): Promise<LoginResult | null> {
  if (forceNew) {
    clearSession();
    logger.info('Forced re-login — cleared previous session and token cache.');
  }
  const generation = getSessionGeneration();
  if (!forceNew && expectedGeneration && generation !== expectedGeneration) return null;

  if (!forceNew) {
    const result = await existingBrowserLogin(generation);
    if (result) return result;
    if (getSessionGeneration() !== generation) return null;
  }

  if (!forceNew && (hasSavedBrowserProfile() || hasSessionState())) {
    const result = await headlessLogin(generation);
    if (result) return result;
    if (getSessionGeneration() !== generation) return null;
    logger.info('Headless login failed — falling back to visible browser...');
  } else if (!forceNew) {
    logger.info('No saved browser profile — opening visible browser for first-time setup...');
  }

  // Pass clearCookiesFirst=true for force_new so the browser profile's cookies
  // are wiped before importing fresh SSO cookies (mirrors msteams-mcp forceNewLogin).
  return headedLogin(forceNew, generation);
}

// ─────────────────────────────────────────────────────────────────────────────
// Token refresh alias
// ─────────────────────────────────────────────────────────────────────────────

let headlessRefresh: { generation: string; promise: Promise<boolean> } | null = null;

export function headlessTokenRefresh(expectedGeneration?: string): Promise<boolean> {
  const current = getSessionGeneration();
  const generation = expectedGeneration ?? current;
  if (generation !== current) return Promise.resolve(false);
  if (headlessRefresh) {
    return headlessRefresh.generation === generation ? headlessRefresh.promise
      : headlessRefresh.promise.then(() => headlessTokenRefresh(generation));
  }
  const promise = headlessLogin(generation).then(result => result !== null)
    .finally(() => { headlessRefresh = null; });
  headlessRefresh = { generation, promise };
  return promise;
}
