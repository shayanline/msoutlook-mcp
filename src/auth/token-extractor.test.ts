import { describe, it, expect, vi, beforeEach } from 'vitest';
import {
  extractTokensFromLocalStorage,
  getOwaLocalStorage,
  type StorageState,
} from './token-extractor.js';
import { OWA_CLIENT_ID } from '../constants.js';

function b64url(obj: unknown): string {
  return Buffer.from(JSON.stringify(obj), 'utf8')
    .toString('base64')
    .replace(/\+/g, '-')
    .replace(/\//g, '_')
    .replace(/=+$/, '');
}

function makeJwt(payload: Record<string, unknown>): string {
  return `eyHEADER.${b64url(payload)}.sig`;
}

const futureSec = () => Math.floor(Date.now() / 1000) + 3600;
const farFutureSec = () => Math.floor(Date.now() / 1000) + 7200;
const pastSec = () => Math.floor(Date.now() / 1000) - 3600;

function entry(value: Record<string, unknown>) {
  return JSON.stringify({ clientId: OWA_CLIENT_ID, ...value });
}

describe('extractTokensFromLocalStorage', () => {
  beforeEach(() => {
    vi.spyOn(process.stderr, 'write').mockImplementation(() => true);
  });

  it('extracts owa, graph, refresh tokens plus upn and tenant', async () => {
    const owaJwt = makeJwt({ exp: futureSec(), upn: 'me@x.com', tid: 'tenant-1' });
    const graphJwt = makeJwt({ exp: futureSec(), upn: 'me@x.com', tid: 'tenant-1' });
    const ls = [
      { name: 'unrelated', value: 'x' },
      {
        name: 'msal.3|acc|login.windows.net|accesstoken|cid|tenant|outlook',
        value: entry({ secret: owaJwt, credentialType: 'AccessToken', target: 'https://outlook.office.com/.default' }),
      },
      {
        name: 'msal.3|acc|login.windows.net|accesstoken|cid|tenant|graph',
        value: entry({ secret: graphJwt, credentialType: 'AccessToken', target: 'https://graph.microsoft.com/.default' }),
      },
      {
        name: 'msal.3|acc|login.windows.net|refreshtoken|cid|||',
        value: entry({ secret: 'REFRESH', credentialType: 'RefreshToken', clientId: OWA_CLIENT_ID }),
      },
    ];
    const result = await extractTokensFromLocalStorage(ls);
    expect(result).not.toBeNull();
    expect(result!.owaToken).toBe(owaJwt);
    expect(result!.graphToken).toBe(graphJwt);
    expect(result!.refreshToken).toBe('REFRESH');
    expect(result!.upn).toBe('me@x.com');
    expect(result!.tenantId).toBe('tenant-1');
    expect(result!.owaTokenExpiry).toBeInstanceOf(Date);
    expect(result!.graphTokenExpiry).toBeInstanceOf(Date);
  });

  it('extracts the opaque consumer owa token with the latest MSAL expiry', async () => {
    const earlierExpiry = futureSec();
    const laterExpiry = farFutureSec();
    const ls = [
      {
        name: 'msal.5|a|x|accesstoken|c|t|owa1',
        value: entry({ secret: 'Ew-earlier', target: 'service::outlook.office.com::mbi_ssl', expiresOn: String(earlierExpiry) }),
      },
      {
        name: 'msal.5|a|x|accesstoken|c|t|owa2',
        value: entry({ secret: 'Ew-later', target: 'service::outlook.office.com::mbi_ssl', expiresOn: String(laterExpiry) }),
      },
      {
        name: 'msal.5|a|x|refreshtoken|c|||',
        value: entry({ secret: 'M.C531-refresh', clientId: OWA_CLIENT_ID }),
      },
    ];
    const result = await extractTokensFromLocalStorage(ls);
    expect(result).not.toBeNull();
    expect(result!.owaToken).toBe('Ew-later');
    expect(result!.owaTokenExpiry).toEqual(new Date(laterExpiry * 1000));
  });

  it('keeps the owa token with the latest expiry', async () => {
    const older = makeJwt({ exp: futureSec() });
    const newer = makeJwt({ exp: farFutureSec() });
    const ls = [
      {
        name: 'msal.3|a|x|accesstoken|c|t|owa1',
        value: entry({ secret: older, target: 'https://outlook.office.com/.default' }),
      },
      {
        name: 'msal.3|a|x|accesstoken|c|t|owa2',
        value: entry({ secret: newer, target: 'https://outlook.office.com/.default' }),
      },
      {
        name: 'msal.3|a|x|refreshtoken|c|||',
        value: entry({ secret: 'R', clientId: OWA_CLIENT_ID }),
      },
    ];
    const result = await extractTokensFromLocalStorage(ls);
    expect(result!.owaToken).toBe(newer);
  });

  it('falls back to preferred_username for upn', async () => {
    const owaJwt = makeJwt({ exp: futureSec(), preferred_username: 'pref@x.com' });
    const ls = [
      {
        name: 'msal.3|a|x|accesstoken|c|t|owa',
        value: entry({ secret: owaJwt, target: 'https://outlook.office.com/.default' }),
      },
      {
        name: 'msal.3|a|x|refreshtoken|c|||',
        value: entry({ secret: 'R', clientId: OWA_CLIENT_ID }),
      },
    ];
    const result = await extractTokensFromLocalStorage(ls);
    expect(result!.upn).toBe('pref@x.com');
    expect(result!.tenantId).toBeUndefined();
  });

  it('skips non-msal keys, bad JSON, missing secret, wrong-client refresh, non-jwt and expired tokens', async () => {
    const owaJwt = makeJwt({ exp: futureSec() });
    const ls = [
      { name: 'notmsal', value: 'whatever' },
      { name: 'msal.bad', value: '{not json' },
      { name: 'msal.nosecret', value: entry({ credentialType: 'AccessToken' }) },
      { name: 'msal.3|a|x|refreshtoken|c|||', value: entry({ secret: 'R', clientId: 'OTHER' }) },
      { name: 'msal.3|a|x|accesstoken|c|t|owa', value: entry({ secret: 'plain-not-jwt', target: 'https://outlook.office.com/.default' }) },
      { name: 'msal.3|a|x|accesstoken|c|t|exp', value: entry({ secret: makeJwt({ exp: pastSec() }), target: 'https://outlook.office.com/.default' }) },
      { name: 'msal.3|a|x|accesstoken|c|t|noexp', value: entry({ secret: makeJwt({ foo: 'bar' }), target: 'https://outlook.office.com/.default' }) },
      { name: 'msal.3|a|x|accesstoken|c|t|noexpiry', value: entry({ secret: 'ey', target: 'https://outlook.office.com/.default' }) },
      { name: 'msal.3|a|x|accesstoken|c|t|badpayload', value: entry({ secret: 'ey.@@bad@@.sig', target: 'https://outlook.office.com/.default' }) },
      { name: 'msal.3|a|x|accesstoken|c|t|good', value: entry({ secret: owaJwt, target: 'https://outlook.office.com/.default' }) },
    ];
    const result = await extractTokensFromLocalStorage(ls);
    // No valid refresh token (wrong clientId), so extraction fails overall
    expect(result).toBeNull();
  });

  it('returns null when there is no owa access token', async () => {
    const ls = [
      {
        name: 'msal.3|a|x|refreshtoken|c|||',
        value: entry({ secret: 'R', clientId: OWA_CLIENT_ID }),
      },
    ];
    expect(await extractTokensFromLocalStorage(ls)).toBeNull();
  });

  it('returns null when the refresh token is missing', async () => {
    const owaJwt = makeJwt({ exp: futureSec() });
    const ls = [
      {
        name: 'msal.3|a|x|accesstoken|c|t|owa',
        value: entry({ secret: owaJwt, target: 'https://outlook.office.com/.default' }),
      },
    ];
    expect(await extractTokensFromLocalStorage(ls)).toBeNull();
  });
});

describe('account binding', () => {
  function credential(account: string, kind: string, target: string, secret: string) {
    return {
      name: `msal.3|${account}|login.windows.net|${kind}|${OWA_CLIENT_ID}|tenant|${target}`,
      value: entry({ secret, homeAccountId: account, realm: 'tenant', clientId: OWA_CLIENT_ID, target }),
    };
  }

  it('does not combine an OWA token with another account refresh token', async () => {
    const result = await extractTokensFromLocalStorage([
      credential('a', 'accesstoken', 'https://outlook.office.com/.default', makeJwt({ exp: futureSec() })),
      credential('b', 'refreshtoken', '', 'refresh-b'),
    ]);
    expect(result).toBeNull();
  });

  it('does not select access tokens issued to another client', async () => {
    const access = credential('a', 'accesstoken', 'https://outlook.office.com/.default', makeJwt({ exp: futureSec() }));
    access.value = entry({ ...JSON.parse(access.value), clientId: 'another-client' });
    expect(await extractTokensFromLocalStorage([
      access, credential('a', 'refreshtoken', '', 'refresh-a'),
    ])).toBeNull();
  });

  it('omits a Graph token owned by another account', async () => {
    const result = await extractTokensFromLocalStorage([
      credential('a', 'accesstoken', 'https://outlook.office.com/.default', makeJwt({ exp: futureSec() })),
      credential('b', 'accesstoken', 'https://graph.microsoft.com/.default', makeJwt({ exp: futureSec() })),
      credential('a', 'refreshtoken', '', 'refresh-a'),
    ]);
    expect(result?.refreshToken).toBe('refresh-a');
    expect(result?.graphToken).toBeUndefined();
  });

  it('uses the active MSAL account when several Outlook accounts are cached', async () => {
    const selected = makeJwt({ exp: futureSec(), upn: 'b@example.test' });
    const result = await extractTokensFromLocalStorage([
      { name: `msal.${OWA_CLIENT_ID}.active-account-filters`, value: entry({ homeAccountId: 'b', tenantId: 'tenant' }) },
      credential('a', 'accesstoken', 'https://outlook.office.com/.default', makeJwt({ exp: farFutureSec() })),
      credential('b', 'accesstoken', 'https://outlook.office.com/.default', selected),
      credential('a', 'refreshtoken', '', 'refresh-a'),
      credential('b', 'refreshtoken', '', 'refresh-b'),
    ]);
    expect(result?.owaToken).toBe(selected);
    expect(result?.refreshToken).toBe('refresh-b');
    expect(result?.upn).toBe('b@example.test');
  });

  it('rejects ambiguous accounts instead of choosing the longest lived token', async () => {
    expect(await extractTokensFromLocalStorage([
      credential('a', 'accesstoken', 'https://outlook.office.com/.default', makeJwt({ exp: farFutureSec() })),
      credential('b', 'accesstoken', 'https://outlook.office.com/.default', makeJwt({ exp: futureSec() })),
      credential('a', 'refreshtoken', '', 'refresh-a'),
      credential('b', 'refreshtoken', '', 'refresh-b'),
    ])).toBeNull();
  });

  it('uses account metadata and MSAL expiry for opaque OWA and Graph tokens', async () => {
    const withExpiry = (target: string, secret: string) => {
      const item = credential('a', 'accesstoken', target, secret);
      return { ...item, value: entry({ ...JSON.parse(item.value), expiresOn: String(futureSec()) }) };
    };
    const result = await extractTokensFromLocalStorage([
      { name: 'msal.3|a|account', value: entry({ homeAccountId: 'a', realm: 'tenant', username: 'a@example.test' }) },
      withExpiry('https://outlook.office.com/.default', 'opaque-owa'),
      withExpiry('https://graph.microsoft.com/.default', 'opaque-graph'),
      credential('a', 'refreshtoken', '', 'refresh-a'),
    ]);
    expect(result).toMatchObject({
      owaToken: 'opaque-owa', graphToken: 'opaque-graph',
      tenantId: 'tenant', upn: 'a@example.test',
    });
  });
});

describe('getOwaLocalStorage', () => {
  it('does not accept a lookalike host or an insecure Outlook origin', () => {
    expect(getOwaLocalStorage({ origins: [
      { origin: 'https://outlook.cloud.microsoft.example.test', localStorage: [] },
      { origin: 'http://outlook.office.com', localStorage: [] },
      { origin: 'invalid URL', localStorage: [] },
    ] })).toBeNull();
  });
  it('returns the localStorage array for the owa origin', () => {
    const state: StorageState = {
      origins: [
        { origin: 'https://other.com', localStorage: [{ name: 'a', value: '1' }] },
        { origin: 'https://outlook.office.com', localStorage: [{ name: 'b', value: '2' }] },
      ],
    };
    expect(getOwaLocalStorage(state)).toEqual([{ name: 'b', value: '2' }]);
  });

  it('prefers outlook.cloud.microsoft over legacy office hosts', () => {
    const state: StorageState = {
      origins: [
        { origin: 'https://outlook.office.com', localStorage: [{ name: 'legacy', value: '1' }] },
        { origin: 'https://outlook.cloud.microsoft', localStorage: [{ name: 'cloud', value: '2' }] },
      ],
    };
    expect(getOwaLocalStorage(state)).toEqual([{ name: 'cloud', value: '2' }]);
  });

  it('accepts outlook.office365.com as an OWA origin', () => {
    const state: StorageState = {
      origins: [
        { origin: 'https://outlook.office365.com', localStorage: [{ name: 'c', value: '3' }] },
      ],
    };
    expect(getOwaLocalStorage(state)).toEqual([{ name: 'c', value: '3' }]);
  });

  it('returns null when no owa origin is present', () => {
    const state: StorageState = {
      origins: [{ origin: 'https://other.com', localStorage: [] }],
    };
    expect(getOwaLocalStorage(state)).toBeNull();
  });

  it('returns null when origins are undefined', () => {
    expect(getOwaLocalStorage({})).toBeNull();
  });
});
