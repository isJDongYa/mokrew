import { extname } from 'node:path';
import { parseWordFieldInstruction } from '@mokrew/document/docx/field-syntax';

type LinkedField = {
  source: string;
  name: string;
  mode: 'picture' | 'text' | 'link' | 'reference';
  bookmark?: string;
  omitPictureCache?: boolean;
};
const allowedSwitches = {
  INCLUDEPICTURE: new Set(['d', '*']),
  INCLUDETEXT: new Set(['!', '*']),
  LINK: new Set(['t', 'a', '*']),
  RD: new Set(['f']),
};
const supportedPictureExtensions = new Set(['.png', '.jpg', '.jpeg', '.gif']);
const allowedTypes = new Set(['Word.Document.12', 'Word.Document.8']);
const maxSize = 8 * 1024 * 1024;

// A URI authority or UNC server is never a local field source. Preserve
// the instruction on import, but do not offer a refresh by its basename.
export function localFieldSource(source: string): boolean {
  // Quoted field tokens unescape pairs of backslashes. Both a literal
  // UNC prefix and an escaped UNC prefix can appear in imported fields.
  if (source.startsWith('\\') || /^[\\/]{2}/u.test(source)) return false;
  if (/^file:/iu.test(source)) {
    if (/^[\\/]{4}/u.test(source.slice(5))) return false;
    try { return !new URL(source).hostname } catch { return false }
  }
  return !/^[a-z][a-z0-9+.-]*:/iu.test(source) || /^[a-z]:[\\/]/iu.test(source);
}

export function readWordLinkedField(instruction: string): LinkedField | undefined {
  const field = parseWordFieldInstruction(instruction, ['c']);
  if (!field) return undefined;
  const { args, command, switches } = field;
  if (!(command === 'INCLUDEPICTURE' || command === 'INCLUDETEXT' || command === 'LINK' || command === 'RD')
    || [...switches.keys()].some(key => !allowedSwitches[command].has(key))) return undefined;
  const source = command === 'LINK' ? args[1] : args[0];
  if (!source || source.length > 2048 || /[\x00-\x1f]/u.test(source)
    || !localFieldSource(source)) return undefined;
  const name = source.split(/[\\/]/u).at(-1);
  if (!name || name.length > 255) return undefined;
  const extension = extname(name).toLowerCase();
  if (command === 'INCLUDEPICTURE' && args.length === 1 && supportedPictureExtensions.has(extension)) {
    return { source, name, mode: 'picture', omitPictureCache: switches.has('d') };
  }
  if (extension !== '.docx' && extension !== '.txt') return undefined;
  if (command === 'INCLUDETEXT' && args.length <= 2) return { source, name, mode: 'text', bookmark: args[1] };
  if (command === 'LINK' && extension === '.docx' && args.length <= 3 && allowedTypes.has(args[0]!) && switches.has('t')) {
    return { source, name, mode: 'link', bookmark: args[2] };
  }
  if (command === 'RD' && extension === '.docx' && args.length === 1) return { source, name, mode: 'reference' };
  return undefined;
}

export function readWordLinkedSource(field: LinkedField, name: unknown, base64: unknown) {
  if (typeof name !== 'string' || /[\\/\x00-\x1f]/u.test(name)
    || name.normalize('NFC').toLowerCase() !== field.name.normalize('NFC').toLowerCase()) {
    throw new Error('Choose the file named in the DOCX linked field');
  }
  if (typeof base64 !== 'string' || !base64.length || base64.length > Math.ceil(maxSize / 3) * 4
    || base64.length % 4 || !/^[a-z0-9+/]+={0,2}$/iu.test(base64)) {
    throw new TypeError('Invalid DOCX linked field file data');
  }
  const bytes = Buffer.from(base64, 'base64');
  if (bytes.length > maxSize) throw new RangeError('A DOCX linked field source must be at most 8 MiB');
  return bytes;
}

export function wordLinkedPicture(bytes: Buffer) {
  if (bytes.length >= 24 && bytes.subarray(0, 8).toString('hex') === '89504e470d0a1a0a'
    && bytes.subarray(12, 16).toString() === 'IHDR') {
    return { mimeType: 'image/png', width: bytes.readUInt32BE(16), height: bytes.readUInt32BE(20) };
  }
  if (bytes.length >= 10 && ['GIF87a', 'GIF89a'].includes(bytes.subarray(0, 6).toString())) {
    return { mimeType: 'image/gif', width: bytes.readUInt16LE(6), height: bytes.readUInt16LE(8) };
  }
  if (bytes.length > 14 && bytes.readUInt16BE(0) === 0xffd8) {
    for (let offset = 2; offset + 9 < bytes.length && bytes[offset] === 0xff;) {
      const segment = bytes[offset + 1]!;
      if (segment === 0xff) { offset++; continue; }
      const length = bytes.readUInt16BE(offset + 2);
      if (length < 2 || offset + length + 2 > bytes.length) break;
      if (length >= 7 && [0xc0, 0xc1, 0xc2, 0xc3, 0xc5, 0xc6, 0xc7, 0xc9, 0xca, 0xcb, 0xcd, 0xce, 0xcf].includes(segment)) {
        return { mimeType: 'image/jpeg', width: bytes.readUInt16BE(offset + 7), height: bytes.readUInt16BE(offset + 5) };
      }
      if (segment === 0xda || segment === 0xd9) break;
      offset += length + 2;
    }
  }
  throw new TypeError('Choose a valid PNG, JPEG or GIF linked picture');
}
