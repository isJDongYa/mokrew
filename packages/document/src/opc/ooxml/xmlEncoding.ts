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
// XML offsets are measured on the BOM-free decoded string. Keep byte order
// and the original signature separate from those offsets during a part edit.
type XmlEncoding = Readonly<{ charset: 'utf-8' | 'utf-16le' | 'utf-16be'; bom: boolean }>;

export function ooxmlXmlEncoding(bytes: Uint8Array): XmlEncoding {
  const [first, second, third] = bytes;
  if (first === 0xff && second === 0xfe) return { charset: 'utf-16le', bom: true };
  if (first === 0xfe && second === 0xff) return { charset: 'utf-16be', bom: true };
  if (first === 0x3c && second === 0) return { charset: 'utf-16le', bom: false };
  if (first === 0 && second === 0x3c) return { charset: 'utf-16be', bom: false };
  return { charset: 'utf-8', bom: first === 0xef && second === 0xbb && third === 0xbf };
}

export function decodeOoxmlXmlSource(bytes: Uint8Array): string {
  return new TextDecoder(ooxmlXmlEncoding(bytes).charset, { fatal: true }).decode(bytes);
}

export function encodeOoxmlXmlSource(text: string, encoding: XmlEncoding): Buffer {
  const source = encoding.bom ? '\ufeff' + text : text;
  if (encoding.charset === 'utf-8') return Buffer.from(source);
  const bytes = Buffer.from(source, 'utf16le');
  return encoding.charset === 'utf-16be' ? bytes.swap16() : bytes;
}
