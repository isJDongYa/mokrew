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
// Unicode cmap formats 4 (BMP) and 12/13 (full repertoire). An unrecognised
// encoding has unknown coverage and must not be reported as a missing glyph.
type Coverage = (code: number) => boolean;
export function cmapCoverage(cmap: Buffer): Coverage | undefined {
  const formats: Coverage[] = [];
  if (cmap.length < 4) return;
  const count = cmap.readUInt16BE(2);
  if (count > 256 || 4 + count * 8 > cmap.length) return;
  const offsets = new Set<number>();
  for (let i = 4; i < 4 + count * 8; i += 8) {
    const platform = cmap.readUInt16BE(i), encoding = cmap.readUInt16BE(i+2);
    if (platform !== 0 && !(platform === 3 && (encoding === 1 || encoding === 10))) continue;
    const start = cmap.readUInt32BE(i+4);
    if (offsets.has(start) || start + 16 > cmap.length) continue;
    offsets.add(start);
    const format = cmap.readUInt16BE(start);
    if (format === 4) {
      const size = cmap.readUInt16BE(start+2), n = cmap.readUInt16BE(start+6) / 2;
      if (!Number.isInteger(n) || size < 16 + 8*n || start+size > cmap.length) continue;
      const end = start+14, begin = end+2*n+2, delta = begin+2*n, offsetsAt = delta+2*n;
      formats.push(code => {
        if (code > 0xffff) return false;
        let lo = 0, hi = n;
        while (lo < hi) {
          const mid = (lo+hi) >>> 1;
          if (cmap.readUInt16BE(end+mid*2) < code) lo = mid+1;
          else hi = mid;
        }
        if (lo === n) return false;
        const k = lo*2, base = cmap.readUInt16BE(begin+k);
        if (code < base) return false;
        const shift = cmap.readInt16BE(delta+k), distance = cmap.readUInt16BE(offsetsAt+k);
        if (!distance) return ((code + shift) & 0xffff) !== 0;
        const pointer = offsetsAt+k+distance+2*(code-base);
        if (pointer+2 > start+size) return false;
        const glyph = cmap.readUInt16BE(pointer);
        return glyph !== 0 && ((glyph+shift)&0xffff) !== 0;
      });
    } else if (format === 12 || format === 13) {
      const size = cmap.readUInt32BE(start+4), n = cmap.readUInt32BE(start+12);
      if (size < 16 + n*12 || start+size > cmap.length) continue;
      formats.push(code => {
        let lo = 0, hi = n;
        while (lo < hi) {
          const mid = (lo+hi) >>> 1, pos = start+16+mid*12;
          const first = cmap.readUInt32BE(pos);
          if (code < first) hi = mid;
          else if (code > cmap.readUInt32BE(pos+4)) lo = mid+1;
          else return cmap.readUInt32BE(pos+8) + (format === 12 ? code-first : 0) !== 0;
        }
        return false;
      });
    }
  }
  return formats.length ? code => formats.some(check => check(code)) : undefined;
}

export function fontTable(directory: Buffer, tag: string) {
  if (directory.length < 12) return;
  const count = directory.readUInt16BE(4);
  if (count > 256 || 12 + count * 16 > directory.length) return;
  for (let i = 12; i < 12 + count * 16; i += 16) {
    if (directory.toString('ascii',i,i+4) === tag) {
      return { offset:directory.readUInt32BE(i+8), length:directory.readUInt32BE(i+12) };
    }
  }
  return undefined;
}

export function embeddedCoverage(bytes:Buffer) {
  const table = fontTable(bytes,'cmap');
  return table && table.length <= 4_194_304 && table.offset+table.length <= bytes.length
    ? cmapCoverage(Buffer.from(bytes.subarray(table.offset, table.offset+table.length))) : undefined;
}

export function coversText(covers: Coverage | undefined, text:string) {
  if (!covers) return undefined;
  for (const character of text) {
    if (/^[\p{Default_Ignorable_Code_Point}\p{Cc}]$/u.test(character)) continue;
    const point = character.codePointAt(0);
    if (point === undefined || !covers(point)) return false;
  }
  return true;
}
