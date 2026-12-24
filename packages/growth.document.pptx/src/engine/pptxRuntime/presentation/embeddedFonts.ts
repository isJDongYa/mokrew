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
import { decompressMtx } from 'mtx-decompressor';

const signatures = new Map([
  ['00010000','font/ttf'], ['74727565','font/ttf'], ['4f54544f','font/otf'],
  ['74746366','font/collection'], ['774f4646','font/woff'], ['774f4632','font/woff2'],
]);
const fontMimes = new Set(signatures.values());
const eotVersions = new Set([0x00010000, 0x00020001, 0x00020002]);
const eotCompressed = 0x04;
const eotXorEncoded = 0x10000000;
const maxDecodedFontBytes = 64 * 1024 * 1024;
type EmbeddedFont = { bytes: Buffer; mimeType: string; encoding: 'sfnt' | 'eot' | 'eot-mtx' };
const compressedFonts = new WeakMap<Uint8Array, EmbeddedFont | false>();

export function isPptxPreviewFontMime(mimeType: unknown): boolean {
  return typeof mimeType === 'string' && fontMimes.has(mimeType);
}

export function readPptxEmbeddedFont(source: Uint8Array): EmbeddedFont | undefined {
  if (source.byteLength < 12) return undefined;
  let bytes = Buffer.from(source.buffer, source.byteOffset, source.byteLength);
  let mimeType = signatures.get(bytes.subarray(0, 4).toString('hex'));
  if (mimeType) return { bytes, mimeType, encoding: 'sfnt' };
  if (bytes.byteLength < 82 || bytes.readUInt16LE(34) !== 0x504c || !eotVersions.has(bytes.readUInt32LE(8))) return undefined;
  const length = bytes.readUInt32LE(0);
  const fontLength = bytes.readUInt32LE(4);
  const flags = bytes.readUInt32LE(12);
  const start = length - fontLength;
  if (length !== bytes.byteLength || fontLength < 12 || start < 82) return undefined;
  bytes = bytes.subarray(start);
  if (flags & eotCompressed) {
    const cached = compressedFonts.get(source);
    if (cached !== undefined) return cached || undefined;
    let result: EmbeddedFont | false = false;
    try {
      const decoded = decompressMtx(bytes, { encrypted: Boolean(flags & eotXorEncoded), maxOutputBytes: maxDecodedFontBytes });
      const font = Buffer.from(decoded.buffer, decoded.byteOffset, decoded.byteLength);
      const mimeType = signatures.get(font.subarray(0, 4).toString('hex'));
      if (mimeType) result = { bytes: font, mimeType, encoding: 'eot-mtx' };
    } catch {
      // Damaged or oversized EOT stays available as an original OPC part.
    }
    compressedFonts.set(source, result);
    return result || undefined;
  }
  if (flags & eotXorEncoded) {
    bytes = Buffer.from(bytes);
    for (let index = 0; index < bytes.length; index++) bytes[index] = itemAt(bytes, index) ^ 0x50;
  }
  mimeType = signatures.get(bytes.subarray(0, 4).toString('hex'));
  if (mimeType) return { bytes, mimeType, encoding: 'eot' };
  return undefined;
}
