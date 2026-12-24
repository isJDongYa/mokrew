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
export class OoxmlZipDirectoryError extends Error {
  readonly code = 'ooxml-zip-central-directory';
  constructor(readonly offset: number) {
    super(`Invalid OOXML ZIP central directory at byte ${offset}`);
  }
}

type ZipEntry = {
  checksum: number;
  flags: number;
  compression: number;
  compressedSize: number;
  originalSize: number;
  name: string;
  localOffset: number;
  nameOffset: number;
  nameLength: number;
  directoryOffset: number;
};

const endOfCentralDirectory = Buffer.from([0x50, 0x4b, 0x05, 0x06]);

export function zipDirectory(input: Uint8Array, limits?: { maxPartUncompressedBytes: number; maxEntries: number }): ZipEntry[] {
  const verifyHeaders = limits !== undefined;
  const data = Buffer.from(input.buffer, input.byteOffset, input.byteLength);
  function invalid(offset: number): never {
    throw new OoxmlZipDirectoryError(Math.max(0, Math.min(offset, data.length)));
  }
  function check(offset: number, length: number): void {
    if (offset < 0 || length < 0 || offset + length > data.length) invalid(offset);
  }
  function word(offset: number): number { check(offset, 2); return data.readUInt16LE(offset) }
  function number(offset: number): number { check(offset, 4); return data.readUInt32LE(offset) }
  function long(offset: number): number {
    check(offset, 8);
    const value = Number(data.readBigUInt64LE(offset));
    return Number.isSafeInteger(value) ? value : invalid(offset);
  }
  // ZIP64 extra fields contain only the values whose corresponding 32-bit
  // fields have overflowed, in uncompressed/compressed/offset order.
  function sizes(start: number, length: number, values: number[], name: string): number[] {
    check(start, length);
    let zip64 = false;
    for (let at = start; at < start + length;) {
      if (at + 4 > start + length) invalid(at);
      const kind = word(at);
      const end = at + 4 + word(at + 2);
      if (end > start + length) invalid(at);
      if (kind === 1) {
        if (zip64) invalid(at);
        zip64 = true;
        let field = at + 4;
        values = values.map(value => {
          if (value !== 0xffffffff) return value;
          field += 8;
          return field <= end ? long(field - 8) : invalid(at);
        });
      }
      if (verifyHeaders && kind === 0xa220) {
        if (end < at + 8 || word(at + 4) !== 0xa028 || data.subarray(at + 8, end).some(byte => byte !== 0)
          || /\/\[[1-9]\d*\]\.(?:last\.)?piece$/u.test(name)) {
          throw new Error('Invalid OPC growth hint for part ' + name);
        }
      }
      at = end;
    }
    if (!zip64 && values.includes(0xffffffff)) invalid(start);
    return values;
  }
  function verify(entry: ZipEntry, wide: boolean): number {
    const { name, localOffset: at, directoryOffset, compression, flags, checksum, originalSize, compressedSize } = entry;
    const payload = zipCompressedPayload(input, entry);
    if (!payload || (compression === 0 && originalSize !== compressedSize))
      throw new Error('OOXML ZIP local header, compression or payload conflicts with directory for part ' + name);
    const defers = (flags & 8) !== 0;
    const localWide = number(at + 18) === 0xffffffff || number(at + 22) === 0xffffffff;
    const [plain, packed] = sizes(at + 30 + entry.nameLength, word(at + 28), [number(at + 22), number(at + 18)], name);
    const matches = (actual: number, expected: number) => actual === expected || (defers && actual === 0);
    if (plain === undefined || packed === undefined || !matches(number(at + 14), checksum) || !matches(plain, originalSize) || !matches(packed, compressedSize))
      throw new Error('OOXML ZIP checksum or length does not match for part ' + name);
    const end = payload.byteOffset - input.byteOffset + payload.length;
    if (!defers) return end;
    const width = wide || localWide ? 8 : 4;
    const read = width === 8 ? long : number;
    const descriptor = (offset: number) => offset + 4 + width * 2 <= directoryOffset
      && number(offset) === checksum && read(offset + 4) === compressedSize && read(offset + 4 + width) === originalSize;
    // The CRC itself can equal the optional signature.
    if (end + 4 <= directoryOffset && number(end) === 0x08074b50 && descriptor(end + 4)) return end + 8 + width * 2;
    if (descriptor(end)) return end + 4 + width * 2;
    throw new Error('OOXML ZIP data descriptor conflicts with directory for part ' + name);
  }
  let trailer = data.length - 22;
  if (trailer < 0) return invalid(data.length);
  if (number(trailer) !== 0x06054b50 || word(trailer + 20) !== 0) {
    // Search only inside the maximum comment span. A signature in a comment
    // is a candidate only when its declared length reaches the end of input.
    const lowerBound = Math.max(0, trailer - 65535);
    const tail = data.subarray(lowerBound);
    do {
      if (trailer <= lowerBound) return invalid(data.length);
      const at = tail.lastIndexOf(endOfCentralDirectory, trailer - lowerBound - 1);
      if (at < 0) return invalid(data.length);
      trailer = lowerBound + at;
    } while (trailer + 22 + word(trailer + 20) !== data.length);
  }
  if (word(trailer + 4) || word(trailer + 6)) return invalid(trailer + 4);
  let count = word(trailer + 10);
  let position = number(trailer + 16);
  let length = number(trailer + 12);
  let limit = trailer;
  if (verifyHeaders && word(trailer + 8) !== count) invalid(trailer + 8);
  if (count === 65535 || position === 0xffffffff || length === 0xffffffff) {
    if (number(trailer - 20) !== 0x07064b50 || number(trailer - 16) !== 0 || number(trailer - 4) !== 1) return invalid(trailer - 20);
    const record = long(trailer - 12);
    if (number(record) !== 0x06064b50 || number(record + 16) || number(record + 20)) return invalid(record);
    if (verifyHeaders && (long(record + 4) < 44 || record + 12 + long(record + 4) !== trailer - 20
      || long(record + 24) !== long(record + 32))) invalid(record);
    count = long(record + 32);
    length = long(record + 40);
    position = long(record + 48);
    limit = record;
  }
  if (position + length > limit || count > Math.floor(length / 46)) return invalid(position);
  const directoryEnd = position + length;
  let files = 0;
  const entries: ZipEntry[] = [];
  const directoryOffset = position;
  const ranges: { start: number; end: number; name: string }[] = [];
  for (let index = 0; index < count; index++) {
    if (position + 46 > directoryEnd || number(position) !== 0x02014b50 || word(position + 34)) return invalid(position);
    const flags = word(position + 8);
    if (flags & 1) throw new Error('Encrypted ZIP entries are not supported in OOXML packages');
    const nameLength = word(position + 28);
    const nameOffset = position + 46;
    const extraLength = word(position + 30);
    const next = nameOffset + nameLength + extraLength + word(position + 32);
    if (next > directoryEnd || (verifyHeaders && next - position > 65535)) invalid(position);
    const raw = data.subarray(nameOffset, nameOffset + nameLength);
    if (verifyHeaders && raw.some(byte => byte > 0x7f)) invalid(nameOffset);
    const name = verifyHeaders ? raw.toString('ascii') : '';
    const fields = [number(position + 24), number(position + 20), number(position + 42)];
    const [originalSize, compressedSize, localOffset] = verifyHeaders
      ? sizes(nameOffset + nameLength, extraLength, fields, name) : fields;
    if (originalSize === undefined || compressedSize === undefined || localOffset === undefined) return invalid(position);
    const entry = { checksum: number(position + 16), flags, compression: word(position + 10),
      compressedSize, originalSize, localOffset,
      nameOffset, nameLength, directoryOffset, name };
    if (limits && !name.endsWith('/')) {
      if (++files > limits.maxEntries)
        throw new Error(`OOXML archive entry count limit exceeded: ${files} > ${limits.maxEntries}`);
      if (entry.originalSize > limits.maxPartUncompressedBytes)
        throw new Error(`OOXML part size limit exceeded for ${name}: ${entry.originalSize} > ${limits.maxPartUncompressedBytes}`);
    }
    entries.push(entry);
    if (verifyHeaders) ranges.push({ start: entry.localOffset, end: verify(entry,
      fields[0] === 0xffffffff || fields[1] === 0xffffffff), name });
    position = next;
  }
  if (verifyHeaders) {
    if (position !== directoryEnd) invalid(position);
    ranges.sort((a, b) => a.start - b.start);
    for (const [i, range] of ranges.entries()) {
      if (i && range.start < itemAt(ranges, i - 1).end) throw new Error('Overlapping OOXML ZIP member: ' + range.name);
    }
  }
  return entries;
}

export function zipCompressedPayload(input: Uint8Array, entry: ZipEntry): Uint8Array | undefined {
  const { localOffset, directoryOffset, nameOffset, nameLength, compressedSize, compression, flags } = entry;
  if (localOffset + 30 > directoryOffset || (compression !== 0 && compression !== 8) || (flags & ~0x080e)) return;
  const data = Buffer.from(input.buffer, input.byteOffset, input.byteLength);
  if (data.readUInt32LE(localOffset) !== 0x04034b50 || data.readUInt16LE(localOffset + 6) !== flags
    || data.readUInt16LE(localOffset + 8) !== compression || data.readUInt16LE(localOffset + 26) !== nameLength) return;
  const localName = localOffset + 30;
  const start = localName + nameLength + data.readUInt16LE(localOffset + 28);
  if (start + compressedSize > directoryOffset
    || !data.subarray(localName, localName + nameLength).equals(data.subarray(nameOffset, nameOffset + nameLength))) return;
  return input.subarray(start, start + compressedSize);
}
