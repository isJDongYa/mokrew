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
import { tableKeys } from './field-values.js';
import { extname } from 'node:path';
import type { Format } from './document-engine.js';
import { binaryTextSample } from './file-text.js';

export type FileKind =
  | { kind: 'document'; format: Format }
  | { kind: 'image'; mime: string }
  | { kind: 'text' }
  | { kind: 'unsupported' };

export const documentExtensions: Readonly<Record<Format, readonly string[]>> = {
  docx: ['.doc', '.docx', '.docm', '.dotx', '.dotm'],
  xlsx: ['.xlsx', '.xlsm', '.xltx', '.xltm'],
  pptx: ['.ppt', '.pptx', '.pptm', '.potx', '.potm', '.ppsx', '.ppsm'],
  pdf: ['.pdf'],
};
const documents = new Map(tableKeys(documentExtensions).flatMap(format =>
  documentExtensions[format].map(extension => [extension, format] as const)));
const images: Readonly<Record<string, string>> = {
  '.apng': 'image/apng', '.avif': 'image/avif', '.bmp': 'image/bmp', '.gif': 'image/gif', '.ico': 'image/x-icon',
  '.jfif': 'image/jpeg', '.jpeg': 'image/jpeg', '.jpg': 'image/jpeg', '.pjp': 'image/jpeg', '.pjpeg': 'image/jpeg',
  '.png': 'image/png', '.tif': 'image/tiff', '.tiff': 'image/tiff', '.webp': 'image/webp',
};
const unsupported = new Set([
  '.7z', '.a', '.aac', '.ar', '.avi', '.bin', '.bz2', '.class', '.cur', '.dmg', '.dll', '.dylib',
  '.eot', '.epub', '.exe', '.gz', '.heic', '.heif', '.iso', '.jar', '.key', '.m4a', '.m4v', '.mov', '.mp3', '.mp4',
  '.mpeg', '.mpg', '.numbers', '.odp', '.ods', '.odt', '.ogg', '.otf', '.pages', '.pyc',
  '.rar', '.so', '.tar', '.tgz', '.ttf', '.wav', '.wasm', '.webm', '.woff', '.woff2', '.xls', '.xlsb', '.xz', '.zip',
]);
const starts = (sample: Buffer, signature: string) => sample.subarray(0, signature.length / 2).equals(Buffer.from(signature, 'hex'));

export function documentFormat(name: string, sample?: Uint8Array): Format | undefined {
  const extension = extname(name).toLowerCase();
  const format = documents.get(extension);
  if (format) return format;
  if (sample && starts(Buffer.from(sample.subarray(0, 5)), '255044462d')) return 'pdf';
  return undefined;
}

export function imageMime(name: string): string | undefined {
  return images[extname(name).toLowerCase()];
}

function imageSignature(sample: Buffer): string | undefined {
  if (starts(sample, '89504e470d0a1a0a')) return 'image/png';
  if (starts(sample, 'ffd8ff')) return 'image/jpeg';
  if (/^GIF8[79]a$/u.test(sample.toString('ascii', 0, 6))) return 'image/gif';
  if (sample.toString('ascii', 0, 4) === 'RIFF' && sample.toString('ascii', 8, 12) === 'WEBP') return 'image/webp';
  if (sample.toString('ascii', 4, 8) === 'ftyp' && ['avif', 'avis'].includes(sample.toString('ascii', 8, 12))) return 'image/avif';
  if (sample.length >= 14 && starts(sample, '424d') && sample.readUInt32LE(6) === 0 && sample.readUInt32LE(10) >= 14) return 'image/bmp';
  if (starts(sample, '00000100')) return 'image/x-icon';
  if (/^(?:49492[ab]00|4d4d002[ab])$/u.test(sample.subarray(0, 4).toString('hex'))) return 'image/tiff';
  return undefined;
}

export function fileKind(name: string, sample: Buffer): FileKind {
  const format = documentFormat(name, sample);
  if (format) return { kind: 'document', format };
  const suffix = extname(name).toLowerCase();
  if (suffix === '.svg') return { kind: 'text' };
  const mime = imageMime(name) ?? imageSignature(sample);
  if (mime) return { kind: 'image', mime };
  if (unsupported.has(suffix) || binaryTextSample(sample)
    || ['504b0304', '504b0506', 'd0cf11e0a1b11ae1', '1f8b', '7f454c46'].some(signature => starts(sample, signature))) {
    return { kind: 'unsupported' };
  }
  return { kind: 'text' };
}
