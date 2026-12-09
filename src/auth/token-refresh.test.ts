import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';

const store = vi.hoisted(() => ({
  readTokenCache: vi.fn(),
  updateTokenCache: vi.fn(),
}));

vi.mock('./session-store.js', () => ({
  readTokenCache: store.readTokenCache,
  updateTokenCache: store.updateTokenCache,
}));

import { refreshOwaToken, refreshGraphToken, isTransientRefreshFailure } from './token-refresh.js';

const baseCache = {
  sessionId: 'session-1',
  owaToken: 'old-owa',
  owaTokenExpiry: 1000,
  refreshToken: 'rt',
  tenantId: 'tenant-1',
  extractedAt: 1,
};

function jsonResponse(body: unknown, ok = true, status = 200) {
  return {
    ok,
    status,
    json: async () => body,
    text: async () => JSON.stringify(body),
  } as unknown as Response;
}

beforeEach(() => {
  vi.spyOn(process.stderr, 'write').mockImplementation(() => true);
  store.readTokenCache.mockReset();
  store.updateTokenCache.mockReset().mockImplementation((session, changes) => {
    const cache = store.readTokenCache();
    if (!cache || cache.sessionId !== session) return null;
    const updated = { ...cache, ...changes };
    store.readTokenCache.mockReturnValue(updated);
    return updated;
  });
});

afterEach(() => {
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
});

describe('refreshOwaToken', () => {
  it('refreshes and caches a new token, rotating the refresh token', async () => {
    store.readTokenCache.mockReturnValue({ ...baseCache });
    const fetchMock = vi.fn().mockResolvedValue(
      jsonResponse({ access_token: 'new-owa', expires_in: 3600, refresh_token: 'new-rt' }),
    );
    vi.stubGlobal('fetch', fetchMock);

    const token = await refreshOwaToken();
    expect(token).toBe('new-owa');
    expect(store.updateTokenCache).toHaveBeenCalledTimes(1);
    const written = store.readTokenCache();
    expect(written.owaToken).toBe('new-owa');
    expect(written.refreshToken).toBe('new-rt');

    // verify request shape
    const [url, init] = fetchMock.mock.calls[0];
    expect(url).toContain('/tenant-1/oauth2/v2.0/token');
    expect(init.method).toBe('POST');
    expect(init.headers.Origin).toBe('https://outlook.office.com');
  });

  it('keeps the existing refresh token when the response omits one', async () => {
    store.readTokenCache.mockReturnValue({ ...baseCache });
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(
      jsonResponse({ access_token: 'new-owa', expires_in: 3600 }),
    ));

    const token = await refreshOwaToken();
    expect(token).toBe('new-owa');
    expect(store.readTokenCache().refreshToken).toBe('rt');
  });

  it('returns null when there is no cache', async () => {
    store.readTokenCache.mockReturnValue(null);
    expect(await refreshOwaToken()).toBeNull();
  });

  it('uses the common authority when an opaque token has no tenant claim', async () => {
    store.readTokenCache.mockReturnValue({ ...baseCache, tenantId: undefined });
    const fetchMock = vi.fn().mockResolvedValue(jsonResponse({ access_token: 'fresh', expires_in: 3600 }));
    vi.stubGlobal('fetch', fetchMock);
    expect(await refreshOwaToken()).toBe('fresh');
    expect(fetchMock.mock.calls[0][0]).toContain('/common/');
  });

  it('returns null on a non-ok HTTP response', async () => {
    store.readTokenCache.mockReturnValue({ ...baseCache });
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(jsonResponse({ error: 'bad' }, false, 400)));
    expect(await refreshOwaToken()).toBeNull();
    expect(store.updateTokenCache).not.toHaveBeenCalled();
    expect(isTransientRefreshFailure('owa')).toBe(false);
  });

  it('returns null on a non-ok response whose body cannot be read', async () => {
    store.readTokenCache.mockReturnValue({ ...baseCache });
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue({
      ok: false,
      status: 500,
      text: async () => { throw new Error('no body'); },
      json: async () => ({}),
    } as unknown as Response));
    expect(await refreshOwaToken()).toBeNull();
  });

  it('returns null and logs a timeout on AbortError', async () => {
    store.readTokenCache.mockReturnValue({ ...baseCache });
    const abort = Object.assign(new Error('aborted'), { name: 'AbortError' });
    vi.stubGlobal('fetch', vi.fn().mockRejectedValue(abort));
    expect(await refreshOwaToken()).toBeNull();
  });

  it('returns null on a generic network Error', async () => {
    store.readTokenCache.mockReturnValue({ ...baseCache });
    vi.stubGlobal('fetch', vi.fn().mockRejectedValue(new Error('netfail')));
    expect(await refreshOwaToken()).toBeNull();
  });

  it('returns null on a non-Error rejection', async () => {
    store.readTokenCache.mockReturnValue({ ...baseCache });
    vi.stubGlobal('fetch', vi.fn().mockRejectedValue('weird'));
    expect(await refreshOwaToken()).toBeNull();
  });

  it('shares a pending refresh with concurrent callers', async () => {
    store.readTokenCache.mockReturnValue({ ...baseCache });
    let release: (v: Response) => void = () => {};
    const hanging = new Promise<Response>(r => { release = r; });
    vi.stubGlobal('fetch', vi.fn().mockReturnValue(hanging));

    const first = refreshOwaToken();
    const second = refreshOwaToken();
    release(jsonResponse({ access_token: 'a', expires_in: 3600 }));
    expect(await Promise.all([first, second])).toEqual(['a', 'a']);
    expect(fetch).toHaveBeenCalledTimes(1);
  });
});

describe('refreshGraphToken', () => {
  it('refreshes and caches the graph token', async () => {
    store.readTokenCache.mockReturnValue({ ...baseCache });
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(
      jsonResponse({ access_token: 'new-graph', expires_in: 3600, refresh_token: 'g-rt' }),
    ));
    const token = await refreshGraphToken();
    expect(token).toBe('new-graph');
    const written = store.readTokenCache();
    expect(written.graphToken).toBe('new-graph');
    expect(written.graphTokenExpiry).toBeGreaterThan(Date.now());
  });

  it('returns null without a cached refresh token', async () => {
    store.readTokenCache.mockReturnValue({ ...baseCache, refreshToken: undefined });
    expect(await refreshGraphToken()).toBeNull();
  });

  it('returns null on a non-ok response', async () => {
    store.readTokenCache.mockReturnValue({ ...baseCache });
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(jsonResponse({}, false, 401)));
    expect(await refreshGraphToken()).toBeNull();
  });

  it('shares a pending Graph refresh with concurrent callers', async () => {
    store.readTokenCache.mockReturnValue({ ...baseCache });
    let release: (v: Response) => void = () => {};
    const hanging = new Promise<Response>(r => { release = r; });
    vi.stubGlobal('fetch', vi.fn().mockReturnValue(hanging));

    const first = refreshGraphToken();
    const second = refreshGraphToken();
    release(jsonResponse({ access_token: 'g', expires_in: 3600 }));
    expect(await Promise.all([first, second])).toEqual(['g', 'g']);
    expect(fetch).toHaveBeenCalledTimes(1);
  });
});

describe('refresh lifecycle', () => {
  it('does not share a previous session renewal with a new account session', async () => {
    store.readTokenCache.mockReturnValue({ ...baseCache });
    let release!: (response: Response) => void;
    const fetchMock = vi.fn()
      .mockReturnValueOnce(new Promise<Response>(resolve => { release = resolve; }))
      .mockResolvedValueOnce(jsonResponse({ access_token: 'fresh-second-account', expires_in: 3600 }));
    vi.stubGlobal('fetch', fetchMock);
    const first = refreshOwaToken();
    await vi.waitFor(() => expect(fetchMock).toHaveBeenCalledOnce());
    store.readTokenCache.mockReturnValue({ ...baseCache, sessionId: 'session-2' });
    const second = refreshOwaToken();
    release(jsonResponse({ access_token: 'discarded-first-account', expires_in: 3600 }));
    expect(await Promise.all([first, second])).toEqual([null, 'fresh-second-account']);
    expect(store.readTokenCache()).toMatchObject({ sessionId: 'session-2', owaToken: 'fresh-second-account' });
  });

  it('preserves both resource updates and uses the newly rotated refresh token', async () => {
    store.readTokenCache.mockReturnValue({ ...baseCache });
    const fetchMock = vi.fn()
      .mockResolvedValueOnce(jsonResponse({ access_token: 'fresh-owa', expires_in: 3600, refresh_token: 'rotated' }))
      .mockResolvedValueOnce(jsonResponse({ access_token: 'fresh-graph', expires_in: 3600 }));
    vi.stubGlobal('fetch', fetchMock);
    expect(await Promise.all([refreshOwaToken(), refreshGraphToken()])).toEqual(['fresh-owa', 'fresh-graph']);
    expect(store.readTokenCache()).toMatchObject({ owaToken: 'fresh-owa', graphToken: 'fresh-graph' });
    expect(new URLSearchParams(fetchMock.mock.calls[1][1].body).get('refresh_token')).toBe('rotated');
  });

  it('does not recreate credentials after logout while HTTP renewal is pending', async () => {
    store.readTokenCache.mockReturnValue({ ...baseCache });
    let release!: (response: Response) => void;
    const fetchMock = vi.fn().mockReturnValue(new Promise<Response>(resolve => { release = resolve; }));
    vi.stubGlobal('fetch', fetchMock);
    const pending = refreshOwaToken();
    await vi.waitFor(() => expect(fetchMock).toHaveBeenCalledOnce());
    store.readTokenCache.mockReturnValue(null);
    release(jsonResponse({ access_token: 'discarded', expires_in: 3600 }));
    expect(await pending).toBeNull();
    expect(store.readTokenCache()).toBeNull();
  });

  it('does not apply a previous account response after another account logs in', async () => {
    store.readTokenCache.mockReturnValue({ ...baseCache });
    let release!: (response: Response) => void;
    vi.stubGlobal('fetch', vi.fn().mockReturnValue(new Promise<Response>(resolve => { release = resolve; })));
    const pending = refreshOwaToken();
    await vi.waitFor(() => expect(fetch).toHaveBeenCalledOnce());
    store.readTokenCache.mockReturnValue({ ...baseCache, sessionId: 'another-session', owaToken: 'another-account' });
    release(jsonResponse({ access_token: 'discarded', expires_in: 3600 }));
    expect(await pending).toBeNull();
    expect(store.readTokenCache().owaToken).toBe('another-account');
  });

  it.each([429, 503])('classifies HTTP %i as a transient renewal failure', async status => {
    store.readTokenCache.mockReturnValue({ ...baseCache });
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(jsonResponse({}, false, status)));
    expect(await refreshOwaToken()).toBeNull();
    expect(isTransientRefreshFailure('owa')).toBe(true);
  });

  it('rejects a malformed success response without overwriting cached tokens', async () => {
    store.readTokenCache.mockReturnValue({ ...baseCache });
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(jsonResponse({ expires_in: 'unknown' })));
    expect(await refreshOwaToken()).toBeNull();
    expect(store.updateTokenCache).not.toHaveBeenCalled();
  });
});

describe('callTokenEndpoint timeout', () => {
  beforeEach(() => {
    vi.useFakeTimers();
    store.readTokenCache.mockReturnValue({ ...baseCache });
  });
  afterEach(() => {
    vi.useRealTimers();
    vi.unstubAllGlobals();
  });

  it('aborts the request once the timeout elapses', async () => {
    vi.stubGlobal('fetch', vi.fn().mockImplementation((_url: string, init: RequestInit) =>
      new Promise<Response>((_resolve, reject) => {
        (init.signal as AbortSignal).addEventListener('abort', () =>
          reject(Object.assign(new Error('aborted'), { name: 'AbortError' })));
      }),
    ));
    const pending = refreshOwaToken();
    await vi.advanceTimersByTimeAsync(10_000);
    expect(await pending).toBeNull();
  });
});
