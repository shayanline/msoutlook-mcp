import { owaCloudSettingsGet } from './client.js';
import { toHtmlBody } from './mail.js';
import { logger } from '../utils/logger.js';

export type SignatureKind = 'new' | 'reply';
export type SignatureFormat = 'HTML' | 'Text';

interface CloudSetting {
  name: string;
  value?: string;
  secondaryKey?: string;
}

function wrapSignature(html: string, name: string): string {
  const escapedName = name
    .replace(/&/g, '&amp;')
    .replace(/"/g, '&quot;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/'/g, '&#39;');
  const flatHtml = html.replace(/>\s+</g, '><').replace(/\s*\r?\n\s*/g, ' ').trim();

  // Outlook uses this named block to recognize and replace an existing signature.
  return `<div id="Signature" data-signature-name="${escapedName}" class="elementToProof"><div><br></div>${flatHtml}</div>`;
}

export async function applyOutlookSignature(
  body: string,
  kind: SignatureKind,
  format: SignatureFormat,
): Promise<string> {
  const content = format === 'HTML' ? toHtmlBody(body) : body;

  try {
    const defaults = await owaCloudSettingsGet<CloudSetting[]>('/settings/', {
      settingname: 'signaturehtml,signaturetxt,roaming_new_signature,roaming_reply_signature',
    });
    const defaultName = defaults.find(
      setting => setting.name.toLowerCase() === `roaming_${kind}_signature`,
    )?.value?.trim();
    const formatKey = format === 'HTML' ? 'htm' : 'txt';
    const legacyKey = format === 'HTML' ? 'signaturehtml' : 'signaturetxt';
    let signature = defaults.find(setting => setting.name.toLowerCase() === legacyKey)?.value;

    if (defaultName) {
      const signatures = await owaCloudSettingsGet<CloudSetting[]>(
        '/settings/account',
        { settingname: defaultName },
        true,
      );
      signature = signatures.find(setting => setting.secondaryKey === formatKey)?.value;
    }
    if (!signature) return content;
    const formattedSignature = format === 'HTML' && defaultName
      ? wrapSignature(signature, defaultName)
      : signature;
    if (content.includes(signature) || content.includes(formattedSignature)) return content;
    if (!content) return formattedSignature;

    return `${content}${format === 'HTML' ? '<br><br>' : '\n\n'}${formattedSignature}`;
  } catch (error) {
    logger.warn('Could not load Outlook signature', error instanceof Error ? error.message : String(error));
    return content;
  }
}
