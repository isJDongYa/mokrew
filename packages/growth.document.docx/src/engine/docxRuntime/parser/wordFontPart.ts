/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import { itemAt } from '@mokrew/contracts/field-values';
const signatures = new Map([
  ['00010000', 'font/ttf'], ['74727565', 'font/ttf'], ['4f54544f', 'font/otf'], ['74746366', 'font/collection'],
]);

export function readWordFontPart(bytes: Buffer, contentType: string | undefined, fontKey: unknown) {
  const obfuscated = contentType === 'application/vnd.openxmlformats-officedocument.obfuscatedFont'
    || !signatures.has(bytes.subarray(0, 4).toString('hex')) && typeof fontKey === 'string';
  if (obfuscated) {
    const key = typeof fontKey === 'string' ? fontKey.replace(/[{}-]/gu, '') : '';
    if (!/^[0-9a-f]{32}$/iu.test(key) || bytes.length < 32) throw new Error('Invalid Word embedded font key');
    const mask = Buffer.from(key, 'hex').reverse();
    bytes = Buffer.from(bytes);
    for (let index = 0; index < 32; index++) bytes[index] = itemAt(bytes, index) ^ itemAt(mask, index % 16);
  }
  const mimeType = signatures.get(bytes.subarray(0, 4).toString('hex'));
  if (!mimeType) throw new Error('Word font part is not an OpenType or TrueType font');
  return { bytes, mimeType };
}
