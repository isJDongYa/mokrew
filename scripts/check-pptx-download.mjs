import {existsSync, readFileSync} from 'node:fs';

// Electron may create the destination before it has written the ZIP trailer.
// Return the exact completed buffer for the subsequent unzip and content checks.
export function completePptxDownload(path) {
  if (!existsSync(path)) return;
  const bytes = readFileSync(path);
  const end = bytes.lastIndexOf(Buffer.from([0x50,0x4b,0x05,0x06]));
  if (end >= 0 && end + 22 <= bytes.length && end + 22 + bytes.readUInt16LE(end + 20) === bytes.length)
    return bytes;
}
