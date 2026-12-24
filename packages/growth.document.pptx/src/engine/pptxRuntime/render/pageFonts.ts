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
import { fontEmbeddingRights } from '@mokrew/contracts/pdf-font-embedding';
import { localFont } from './localFonts.js';
import { embeddedCoverage } from './fontCoverage.js';
import { createHash } from 'node:crypto';
import { pictureDevice } from '../pictureDevice.js';
import { readPptxResourceBytes } from '../ast/resourceBytes.js';
import { readPptxEmbeddedFont } from '../presentation/embeddedFonts.js';
import type { Source } from './pageRaster.js';

type Font = typeof import('@napi-rs/canvas')['GlobalFonts'];
type FontKey = NonNullable<ReturnType<Font['register']>>;
type Access = ReturnType<typeof access>;
type Face = { covers?: ReturnType<typeof embeddedCoverage>; alias?: string; reason?: string; encoding?: string; resourceId?: string; digest?: string; access?: Access };

// Read fsType from the decoded sfnt. Do not infer permission from a file name,
// a successful decompression, or the fact that the original already embeds it.
function access(bytes: Buffer) {
  if (bytes.length < 12) return;
  const count = bytes.readUInt16BE(4);
  if (count > 4096 || 12 + count * 16 > bytes.length) return;
  for (let i = 12; i < 12 + count * 16; i += 16) {
    if (bytes.toString('ascii', i, i + 4) !== 'OS/2') continue;
    const start = bytes.readUInt32BE(i + 8), size = bytes.readUInt32BE(i + 12);
    if (size < 10 || start + size > bytes.length) return;
    const fsType = bytes.readUInt16BE(start + 8);
    const { preview, editable, noSubsetting, bitmapOnly } = fontEmbeddingRights(fsType,bytes.readUInt16BE(start));
    return { fsType, preview, editable, noSubsetting, bitmapOnly,
      embedding: !preview ? 'restricted' : !editable ? 'preview-print' : fsType & 8 ? 'editable' : 'installable' };
  }
  return undefined;
}

// Canvas font registration is process-wide. Scope aliases to the exact bytes,
// register only demanded variants and always release the keys before returning.
export function pageFonts(source: Source, resources: Map<string, string>) {
  const { GlobalFonts } = pictureDevice();
  const names = new Map<string, Record<string, { resourceId?: string; status?: string }> | null>();
  for (const family of source.ast.presentation.embeddedFonts ?? []) {
    if (!family.typeface) continue;
    const name = family.typeface.trim().toLowerCase();
    names.set(name, names.has(name) ? null : family.variants);
  }
  const loaded = new Map<string, Face>();
  const keys: FontKey[] = [];
  // Canvas enumerates installed families for each has() call. A synchronous
  // page pass can reuse family availability, but never glyph coverage.
  const available = new Map<string, boolean>();
  function has(family: string) {
    const known = available.get(family);
    if (known !== undefined) return known;
    const present = GlobalFonts.has(family);
    available.set(family, present);
    return present;
  }
  let remaining = 64 * 1024 * 1024;
  function load(resourceId: string): Face {
    if (keys.length >= 64 || remaining <= 0) return { reason: 'embedded-font-budget' };
    const bytes = readPptxResourceBytes(source.ast, source.entries, resourceId);
    if (!bytes) return { reason: 'missing-font-resource' };
    const font = readPptxEmbeddedFont(bytes);
    if (!font) return { reason: 'damaged-font' };
    remaining -= font.bytes.length;
    if (remaining < 0) return { reason: 'embedded-font-budget' };
    const digest = createHash('sha256').update(font.bytes).digest('hex');
    resources.set(resourceId, createHash('sha256').update(bytes).digest('hex'));
    const rights = access(font.bytes);
    const info = { resourceId, encoding: font.encoding, digest, access: rights };
    if (!rights?.preview) return { ...info, reason: rights ? 'restricted-font' : 'unknown-font-permissions' };
    const alias = 'MokrewEmbedded' + digest;
    const key = GlobalFonts.register(font.bytes, alias);
    if (!key) return { ...info, reason: 'invalid-font' };
    available.clear();
    keys.push(key);
    return { ...info, alias, covers:embeddedCoverage(font.bytes) };
  }
  function resolve(family: string, variant: string): Face | undefined {
    const variants = names.get(family.trim().toLowerCase());
    if (variants === undefined) return;
    if (!variants) return { reason: 'ambiguous-font' };
    const item = variants[variant];
    if (!item?.resourceId || item.status !== 'available') return { reason: item ? 'missing-font-resource' : 'missing-font-variant' };
    if (!loaded.has(item.resourceId)) {
      try { loaded.set(item.resourceId, load(item.resourceId)); }
      catch { loaded.set(item.resourceId, { reason: 'invalid-font' }); }
    }
    return loaded.get(item.resourceId);
  }
  const local = new Map<string,ReturnType<typeof localFont>>();
  function system(family:string,variant:string) {
    const key = JSON.stringify([family,variant]);
    if (!local.has(key)) local.set(key,localFont(family,variant));
    return local.get(key);
  }
  return { has, resolve, system, close() { if (keys.length) GlobalFonts.removeBatch(keys.splice(0)); } };
}
export type PageFonts = ReturnType<typeof pageFonts>;
