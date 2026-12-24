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
const maxFontBytes = 20 * 1024 * 1024;

export type PdfFontEmbeddingPermission = 'installable' | 'editable' | 'read-only' | 'restricted' | 'bitmap-only' | 'unknown' | 'unsupported';

export function inspectPdfFontEmbedding(bytes: Uint8Array): PdfFontEmbeddingPermission {
  if (bytes.length < 12 || bytes.length > maxFontBytes) return 'unsupported';
  const sfnt = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const count = sfnt.getUint16(4);
  if (sfnt.getUint32(0) !== 0x00010000 || 12 + count * 16 > bytes.length) return 'unsupported';
  const tables = new Map<number, [number, number]>();
  for (let index = 0; index < count; index++) {
    const record = 12 + index * 16;
    const tag = sfnt.getUint32(record);
    const start = sfnt.getUint32(record + 8);
    const length = sfnt.getUint32(record + 12);
    if (start < 12 + count * 16 || start + length > bytes.length || tables.has(tag)) return 'unsupported';
    tables.set(tag, [start, length]);
  }
  // These files embed their complete static TrueType glyph program.
  const required = [0x68656164, 0x68686561, 0x686d7478, 0x6d617870, 0x636d6170, 0x676c7966, 0x6c6f6361];
  if (tables.has(0x66766172) || !required.every(tag => tables.has(tag))) return 'unsupported';
  const os2 = tables.get(0x4f532f32);
  if (!os2 || os2[1] < 10) return 'unknown';
  const version = sfnt.getUint16(os2[0]);
  if (version > 5) return 'unknown';
  const flags = sfnt.getUint16(os2[0] + 8);
  return fontEmbeddingRights(flags,version).permission;
}

// OS/2.fsType governs embedded font programs, not the document or its
// author. Reading an existing document never authorizes extraction of a
// reusable font. The host still needs consent for a standalone export.
export function fontEmbeddingRights(fsType: number, version = 5) {
  const valid = Number.isInteger(fsType) && fsType >= 0 && fsType <= 0xffff &&
    Number.isInteger(version) && version >= 0 && version <= 5;
  const bitmapOnly = version >= 2 && !!(fsType & 0x0200);
  const noSubsetting = version >= 2 && !!(fsType & 0x0100);
  const usage = fsType & 0x000f;
  const permission: PdfFontEmbeddingPermission = !valid ? 'unknown' : bitmapOnly ? 'bitmap-only'
    : usage === 0 ? 'installable' : usage === 8 ? 'editable' : usage === 4 ? 'read-only'
    : usage === 2 ? 'restricted' : 'unknown';
  const editable = canEmbedEditablePdfFont(permission);
  const preview = editable || permission === 'read-only';
  return {fsType, permission, preview, editable, bitmapOnly, noSubsetting,
    subset:preview && !noSubsetting, extractCandidate:permission === 'installable' && !(fsType & ~0x0100)};
}

export function canEmbedEditablePdfFont(permission: PdfFontEmbeddingPermission): boolean {
  return permission === 'editable' || permission === 'installable';
}
