import { beforeEach, describe, expect, it, vi } from 'vitest';

vi.mock('./client.js', () => ({ owaCloudSettingsGet: vi.fn(), owaPost: vi.fn() }));
vi.mock('../utils/logger.js', () => ({ logger: { warn: vi.fn() } }));

import { owaCloudSettingsGet, owaPost } from './client.js';
import { createDraft } from './mail.js';
import { applyOutlookSignature } from './signatures.js';
import { logger } from '../utils/logger.js';

const mCloudGet = vi.mocked(owaCloudSettingsGet);

beforeEach(() => vi.resetAllMocks());

describe('applyOutlookSignature', () => {
  it('marks the selected new HTML signature while preserving images and links', async () => {
    const signature = '<div><img src="data:image/png;base64,AAA"><a href="https://example.com/book?a=1&amp;b=2">Book</a></div>';
    mCloudGet
      .mockResolvedValueOnce([{ name: 'roaming_new_signature', value: 'Work' }])
      .mockResolvedValueOnce([{ name: 'Work', secondaryKey: 'htm', value: signature }]);

    const result = await applyOutlookSignature('Hello\nworld', 'new', 'HTML');

    expect(result).toBe(
      `Hello<br>world<br><br><div id="Signature" data-signature-name="Work" class="elementToProof"><div><br></div>${signature}</div>`,
    );
    expect(mCloudGet).toHaveBeenNthCalledWith(1, '/settings/', {
      settingname: 'signaturehtml,signaturetxt,roaming_new_signature,roaming_reply_signature',
    });
    expect(mCloudGet).toHaveBeenNthCalledWith(2, '/settings/account', { settingname: 'Work' }, true);
  });

  it('uses the selected reply text signature for replies and forwards', async () => {
    mCloudGet
      .mockResolvedValueOnce([{ name: 'roaming_reply_signature', value: 'Short' }])
      .mockResolvedValueOnce([{ name: 'Short', secondaryKey: 'txt', value: 'Regards\nSam' }]);

    await expect(applyOutlookSignature('Reply body', 'reply', 'Text')).resolves.toBe(
      'Reply body\n\nRegards\nSam',
    );
  });

  it.each([
    ['new', 'HTML', 'SDT', 'Hello<br><br><div id="Signature" data-signature-name="SDT" class="elementToProof"><div><br></div><div>Sam</div></div>'],
    ['reply', 'HTML', 'ReplySDT', 'Hello<br><br><div id="Signature" data-signature-name="ReplySDT" class="elementToProof"><div><br></div><div>Sam</div></div>'],
    ['new', 'Text', 'SDT', 'Hello\n\nRegards\nSam'],
    ['reply', 'Text', 'ReplySDT', 'Hello\n\nRegards\nSam'],
  ] as const)('resolves mixed case settings for %s messages in %s format', async (kind, format, defaultName, expected) => {
    mCloudGet
      .mockResolvedValueOnce([
        { name: 'signaturehtml', value: 'SDT' },
        { name: 'signaturetxt', value: 'SDT' },
        { name: 'Roaming_Reply_Signature', value: ' ReplySDT ' },
        { name: 'Roaming_New_Signature', value: ' SDT ' },
      ])
      .mockResolvedValueOnce([
        { name: defaultName, secondaryKey: 'htm', value: '<div>Sam</div>' },
        { name: defaultName, secondaryKey: 'rtf', value: '{\\rtf1 Sam}' },
        { name: defaultName, secondaryKey: 'txt', value: 'Regards\nSam' },
      ]);

    await expect(applyOutlookSignature('Hello', kind, format)).resolves.toBe(expected);
    expect(mCloudGet).toHaveBeenCalledTimes(2);
    expect(mCloudGet).toHaveBeenNthCalledWith(2, '/settings/account', { settingname: defaultName }, true);
  });

  it('escapes the selected signature name in the HTML attribute', async () => {
    const name = `R&D "Sales" <Team> 'UK'`;
    mCloudGet
      .mockResolvedValueOnce([{ name: 'roaming_new_signature', value: name }])
      .mockResolvedValueOnce([{ name, secondaryKey: 'htm', value: '<div>Sam</div>' }]);

    await expect(applyOutlookSignature('Hello', 'new', 'HTML')).resolves.toBe(
      'Hello<br><br><div id="Signature" data-signature-name="R&amp;D &quot;Sales&quot; &lt;Team&gt; &#39;UK&#39;" class="elementToProof"><div><br></div><div>Sam</div></div>',
    );
    expect(mCloudGet).toHaveBeenNthCalledWith(2, '/settings/account', { settingname: name }, true);
  });

  it.each([
    '<div><span>Sam</span> <span>Smith</span></div>',
    '\r\n  <div>\r\n  <span>Regards</span>\n  <span>Sam\n  Smith</span>\r\n  </div>\n',
    '<pre>Regards\n  Sam Smith</pre>',
  ])('preserves stored signature whitespace in %j without changing the message body', async signature => {
    mCloudGet
      .mockResolvedValueOnce([{ name: 'roaming_new_signature', value: 'Work' }])
      .mockResolvedValueOnce([{ name: 'Work', secondaryKey: 'htm', value: signature }]);

    await expect(applyOutlookSignature('<div>Hello\nworld</div>', 'new', 'HTML')).resolves.toBe(
      `<div>Hello\nworld</div><br><br><div id="Signature" data-signature-name="Work" class="elementToProof"><div><br></div>${signature}</div>`,
    );
  });

  it('uses the legacy Outlook signature when roaming signatures are unavailable', async () => {
    mCloudGet.mockResolvedValueOnce([
      { name: 'signaturehtml', value: '<div>Legacy signature</div>' },
      { name: 'signaturetxt', value: 'Legacy signature' },
    ]);

    await expect(applyOutlookSignature('Hello', 'new', 'HTML')).resolves.toBe(
      'Hello<br><br><div>Legacy signature</div>',
    );
    expect(mCloudGet).toHaveBeenCalledTimes(1);
  });

  it.each([
    ['HTML', 'Hello<br><br><div>Legacy signature</div>'],
    ['Text', 'Hello\n\nLegacy signature'],
  ] as const)('resolves mixed case legacy settings in %s format', async (format, expected) => {
    mCloudGet.mockResolvedValueOnce([
      { name: 'SignatureHtml', value: '<div>Legacy signature</div>' },
      { name: 'SIGNATURETXT', value: 'Legacy signature' },
    ]);

    await expect(applyOutlookSignature('Hello', 'new', format)).resolves.toBe(expected);
    expect(mCloudGet).toHaveBeenCalledTimes(1);
  });

  it('returns the original body when no default signature is selected', async () => {
    mCloudGet.mockResolvedValueOnce([]);

    await expect(applyOutlookSignature('Hello\nworld', 'new', 'HTML')).resolves.toBe('Hello\nworld');
    expect(mCloudGet).toHaveBeenCalledTimes(1);
  });

  it('uses the signature without a leading gap when the body is empty', async () => {
    const signature = '<div>Sam</div>';
    mCloudGet
      .mockResolvedValueOnce([{ name: 'roaming_reply_signature', value: 'Short' }])
      .mockResolvedValueOnce([{ name: 'Short', secondaryKey: 'htm', value: signature }]);

    await expect(applyOutlookSignature('', 'reply', 'HTML')).resolves.toBe(
      `<div id="Signature" data-signature-name="Short" class="elementToProof"><div><br></div>${signature}</div>`,
    );
  });

  it('does not append a signature already present in the body', async () => {
    const signature = '<div>Sam</div>';
    mCloudGet
      .mockResolvedValueOnce([{ name: 'roaming_new_signature', value: 'Work' }])
      .mockResolvedValueOnce([{ name: 'Work', secondaryKey: 'htm', value: signature }]);

    await expect(applyOutlookSignature(`Hello<br>${signature}`, 'new', 'HTML')).resolves.toBe(
      `Hello<br>${signature}`,
    );
  });

  it('does not duplicate a wrapped signature whose stored HTML contains line breaks', async () => {
    const defaults = [{ name: 'roaming_new_signature', value: 'Work' }];
    const signatures = [{ name: 'Work', secondaryKey: 'htm', value: '<div>\nSam\n</div>' }];
    mCloudGet
      .mockResolvedValueOnce(defaults)
      .mockResolvedValueOnce(signatures)
      .mockResolvedValueOnce(defaults)
      .mockResolvedValueOnce(signatures);

    const body = await applyOutlookSignature('Hello', 'new', 'HTML');

    await expect(applyOutlookSignature(body, 'new', 'HTML')).resolves.toBe(body);
  });

  it.each([
    '<div id="Signature" data-signature-name="Work" class="elementToProof"><div style="font-family:Arial; font-size:11pt"><br></div><div><span>Sam</span></div></div>',
    '<DIV data-signature-name=\'Other &amp; Personal\' class="elementToProof" ID = \'Signature\'><div>Sam</div></DIV>',
    '<div title="Sam > Smith" id=Signature data-signature-name=Work><div>Sam</div></div>',
  ])('keeps an existing Outlook signature block unchanged: %s', async signature => {
    const body = `<div>Hello</div>${signature}`;
    mCloudGet
      .mockResolvedValueOnce([{ name: 'roaming_new_signature', value: 'Work' }])
      .mockResolvedValueOnce([{ name: 'Work', secondaryKey: 'htm', value: '<div>\n  <span>Sam</span>\n</div>' }]);

    await expect(applyOutlookSignature(body, 'new', 'HTML')).resolves.toBe(body);
    expect(mCloudGet).not.toHaveBeenCalled();
  });

  it.each([
    '<!-- <div id="Signature" data-signature-name="Work">Sam</div> -->',
    '<div title=\'id="Signature" data-signature-name="Work"\'>Example</div>',
    '<div data-id="Signature" data-signature-name="Work">Example</div>',
    '<div id="SignaturePreview" data-signature-name="Work">Example</div>',
  ])('still adds a signature when the body only contains a misleading marker: %s', async body => {
    mCloudGet
      .mockResolvedValueOnce([{ name: 'roaming_new_signature', value: 'Work' }])
      .mockResolvedValueOnce([{ name: 'Work', secondaryKey: 'htm', value: '<div>Sam</div>' }]);

    await expect(applyOutlookSignature(body, 'new', 'HTML')).resolves.toBe(
      `${body}<br><br><div id="Signature" data-signature-name="Work" class="elementToProof"><div><br></div><div>Sam</div></div>`,
    );
  });

  it.each(['no default', 'missing HTML version', 'settings unavailable'] as const)(
    'escapes an unsigned draft body once when there is %s',
    async scenario => {
      if (scenario === 'no default') {
        mCloudGet.mockResolvedValueOnce([]);
      } else if (scenario === 'missing HTML version') {
        mCloudGet
          .mockResolvedValueOnce([{ name: 'roaming_new_signature', value: 'Work' }])
          .mockResolvedValueOnce([{ name: 'Work', secondaryKey: 'txt', value: 'Regards\nSam' }]);
      } else {
        mCloudGet.mockRejectedValueOnce(new Error('endpoint changed'));
      }

      const body = await applyOutlookSignature('R&D budget < 5 & fees > 2', 'new', 'HTML');
      await createDraft({ to: ['sam@example.com'], subject: 'Budget', body });

      expect(owaPost).toHaveBeenCalledWith('/messages', expect.objectContaining({
        Body: { ContentType: 'HTML', Content: 'R&amp;D budget &lt; 5 &amp; fees &gt; 2' },
      }));
    },
  );

  it('keeps email composition available when cloud settings fail', async () => {
    mCloudGet.mockRejectedValueOnce(new Error('endpoint changed'));

    await expect(applyOutlookSignature('Hello', 'new', 'HTML')).resolves.toBe('Hello');
    expect(logger.warn).toHaveBeenCalledWith('Could not load Outlook signature', 'endpoint changed');
  });
});
