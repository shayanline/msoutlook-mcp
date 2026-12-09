/**
 * HTTP-based token refresh.
 *
 * Uses the OWA first-party client ID (public SPA — no client secret needed) to
 * exchange a cached refresh token for new access tokens via the standard
 * OAuth2 token endpoint.
 *
 * Key detail (from msteams-mcp): the Origin header is REQUIRED for SPA
 * client IDs. Azure AD validates that refresh token grants from SPA clients
 * include a cross-origin Origin header matching a registered redirect URI.
 * Without it Azure AD returns AADSTS9002327.
 */

import { logger } from '../utils/logger.js';
import { OWA_CLIENT_ID, OWA_SCOPE, GRAPH_SCOPE, OWA_BASE } from '../constants.js';
import { readTokenCache, updateTokenCache } from './session-store.js';

// ─────────────────────────────────────────────────────────────────────────────
// Share work per resource and serialize HTTP grants that rotate the same token.
// ─────────────────────────────────────────────────────────────────────────────

type Resource = 'owa' | 'graph';
type Failure = 'transient' | 'reauth' | 'cancelled' | null;
const pending: Record<Resource, {
  session: string | undefined;
  promise: Promise<string | null>;
} | null> = { owa: null, graph: null };
const failures: Record<Resource, Failure> = { owa: null, graph: null };
let queue: Promise<unknown> = Promise.resolve();

export function isTransientRefreshFailure(resource: Resource): boolean {
  return failures[resource] === 'transient';
}

// ─────────────────────────────────────────────────────────────────────────────
// Core HTTP call
// ─────────────────────────────────────────────────────────────────────────────

interface TokenResponse {
  access_token: string;
  refresh_token?: string;
  expires_in: number;
  scope?: string;
}

class RefreshError extends Error {
  constructor(readonly failure: Exclude<Failure, null>) {
    super(`Token renewal failed (${failure}).`);
  }
}

const REFRESH_TIMEOUT_MS = 10_000;

async function callTokenEndpoint(
  tenantId: string,
  refreshToken: string,
  scope: string,
): Promise<TokenResponse> {
  const url = `https://login.microsoftonline.com/${encodeURIComponent(tenantId)}/oauth2/v2.0/token`;

  const body = new URLSearchParams({
    client_id: OWA_CLIENT_ID,
    grant_type: 'refresh_token',
    refresh_token: refreshToken,
    scope,
  });

  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), REFRESH_TIMEOUT_MS);

  try {
    const res = await fetch(url, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/x-www-form-urlencoded',
        // Required for SPA public clients — Azure AD returns AADSTS9002327 without this
        'Origin': OWA_BASE,
      },
      body: body.toString(),
      signal: controller.signal,
    });

    if (!res.ok) {
      const error = await res.json().catch(() => ({})) as { error?: string };
      const transient = res.status === 429 || res.status >= 500
        || error.error === 'temporarily_unavailable' || error.error === 'server_error';
      logger.warn(`Token refresh HTTP ${res.status}`);
      throw new RefreshError(transient ? 'transient' : 'reauth');
    }

    const response = await res.json() as TokenResponse;
    if (typeof response.access_token !== 'string' || !response.access_token
      || !Number.isFinite(response.expires_in) || response.expires_in <= 0
      || !Number.isFinite(new Date(Date.now() + response.expires_in * 1000).getTime())
      || (response.refresh_token !== undefined && typeof response.refresh_token !== 'string')) {
      throw new RefreshError('transient');
    }
    return response;
  } catch (err) {
    if (err instanceof RefreshError) throw err;
    if (err instanceof Error && err.name === 'AbortError') {
      logger.warn('Token refresh request timed out');
    } else {
      logger.warn('Token refresh network error', err instanceof Error ? err.message : String(err));
    }
    throw new RefreshError('transient');
  } finally {
    clearTimeout(timer);
  }
}

// ─────────────────────────────────────────────────────────────────────────────
// Public refresh functions
// ─────────────────────────────────────────────────────────────────────────────

/**
 * Refresh the OWA access token via HTTP.
 * Returns the new access token on success, null on failure.
 * Concurrent callers await the same renewal.
 */
export async function refreshOwaToken(expectedSession?: string): Promise<string | null> {
  return refresh('owa', expectedSession);
}

/**
 * Refresh the Graph access token via HTTP.
 */
export async function refreshGraphToken(expectedSession?: string): Promise<string | null> {
  return refresh('graph', expectedSession);
}

function refresh(resource: Resource, session?: string): Promise<string | null> {
  const expectedSession = session ?? readTokenCache()?.sessionId;
  const active = pending[resource];
  if (active) {
    return active.session === expectedSession ? active.promise
      : active.promise.then(() => refresh(resource, expectedSession));
  }
  const task = queue.then(async () => {
    failures[resource] = null;
    const cache = readTokenCache();
    if (!cache?.refreshToken || !expectedSession || cache.sessionId !== expectedSession) {
      failures[resource] = 'cancelled';
      return null;
    }
    try {
      const response = await callTokenEndpoint(
        cache.tenantId ?? 'common', cache.refreshToken, resource === 'owa' ? OWA_SCOPE : GRAPH_SCOPE,
      );
      const updated = updateTokenCache(expectedSession, {
        ...(resource === 'owa' ? {
          owaToken: response.access_token, owaTokenExpiry: Date.now() + response.expires_in * 1000,
        } : {
          graphToken: response.access_token, graphTokenExpiry: Date.now() + response.expires_in * 1000,
        }),
        ...(response.refresh_token ? { refreshToken: response.refresh_token } : {}),
        extractedAt: Date.now(),
      });
      if (!updated) {
        failures[resource] = 'cancelled';
        return null;
      }
      return response.access_token;
    } catch (error) {
      failures[resource] = error instanceof RefreshError ? error.failure : 'transient';
      return null;
    }
  });
  queue = task.catch(() => {});
  const promise = task.finally(() => { pending[resource] = null; });
  pending[resource] = { session: expectedSession, promise };
  return promise;
}
