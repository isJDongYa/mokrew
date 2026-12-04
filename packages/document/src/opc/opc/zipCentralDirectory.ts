export function zipChecksums(input: Uint8Array): number[] {
  const data = Buffer.from(input.buffer, input.byteOffset, input.byteLength);
  function invalid(): never { throw new Error('Invalid OOXML ZIP central directory') }
  function check(offset: number, length: number): void {
    if (offset < 0 || length < 0 || offset + length > data.length) invalid();
  }
  function word(offset: number): number { check(offset, 2); return data.readUInt16LE(offset) }
  function number(offset: number): number { check(offset, 4); return data.readUInt32LE(offset) }
  function long(offset: number): number {
    check(offset, 8);
    const value = Number(data.readBigUInt64LE(offset));
    return Number.isSafeInteger(value) ? value : invalid();
  }
  let trailer = data.length - 22;
  const lowerBound = Math.max(0, trailer - 65535);
  while (trailer >= lowerBound
    && (number(trailer) !== 0x06054b50 || trailer + 22 + word(trailer + 20) !== data.length)) trailer--;
  if (trailer < lowerBound || word(trailer + 4) || word(trailer + 6)) return invalid();
  let count = word(trailer + 10);
  let position = number(trailer + 16);
  let length = number(trailer + 12);
  let limit = trailer;
  if (count === 65535 || position === 0xffffffff || length === 0xffffffff) {
    if (number(trailer - 20) !== 0x07064b50 || number(trailer - 16) !== 0 || number(trailer - 4) !== 1) return invalid();
    const record = long(trailer - 12);
    if (number(record) !== 0x06064b50 || number(record + 16) || number(record + 20)) return invalid();
    count = long(record + 32);
    length = long(record + 40);
    position = long(record + 48);
    limit = record;
  }
  if (position + length > limit || count > Math.floor(length / 46)) return invalid();
  const directoryEnd = position + length;
  const checksums: number[] = [];
  for (let index = 0; index < count; index++) {
    if (position + 46 > directoryEnd || number(position) !== 0x02014b50 || word(position + 34)) return invalid();
    const flags = word(position + 8);
    if (flags & 1) throw new Error('Encrypted ZIP entries are not supported in OOXML packages');
    checksums.push(number(position + 16));
    position += 46 + word(position + 28) + word(position + 30) + word(position + 32);
    if (position > directoryEnd) return invalid();
  }
  return checksums;
}
