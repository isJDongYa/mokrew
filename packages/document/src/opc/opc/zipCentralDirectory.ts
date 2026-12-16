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
  localOffset: number;
  nameOffset: number;
  nameLength: number;
  directoryOffset: number;
};

const endOfCentralDirectory = Buffer.from([0x50, 0x4b, 0x05, 0x06]);

export function zipDirectory(input: Uint8Array): ZipEntry[] {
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
  if (count === 65535 || position === 0xffffffff || length === 0xffffffff) {
    if (number(trailer - 20) !== 0x07064b50 || number(trailer - 16) !== 0 || number(trailer - 4) !== 1) return invalid(trailer - 20);
    const record = long(trailer - 12);
    if (number(record) !== 0x06064b50 || number(record + 16) || number(record + 20)) return invalid(record);
    count = long(record + 32);
    length = long(record + 40);
    position = long(record + 48);
    limit = record;
  }
  if (position + length > limit || count > Math.floor(length / 46)) return invalid(position);
  const directoryEnd = position + length;
  const entries: ZipEntry[] = [];
  const directoryOffset = position;
  for (let index = 0; index < count; index++) {
    if (position + 46 > directoryEnd || number(position) !== 0x02014b50 || word(position + 34)) return invalid(position);
    const flags = word(position + 8);
    if (flags & 1) throw new Error('Encrypted ZIP entries are not supported in OOXML packages');
    const nameLength = word(position + 28);
    entries.push({ checksum: number(position + 16), flags, compression: word(position + 10),
      compressedSize: number(position + 20), localOffset: number(position + 42),
      nameOffset: position + 46, nameLength, directoryOffset });
    position += 46 + nameLength + word(position + 30) + word(position + 32);
    if (position > directoryEnd) return invalid(directoryEnd);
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
