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
import { tableKeys, evictOldest, itemAt, isList } from './field-values.js';
import { decodeJson } from './json-values.js';
import { byteChunks } from './streams.js';
import { createHash } from 'node:crypto';
import { analyse } from 'chardet';
import iconv from 'iconv-lite';
import type { FileEnvironment } from './environment.js';
import { textEncoding, textEncodings } from './file-encodings.js';
import type { TextEncoding } from './file-encodings.js';
import type { TextPage } from './schema.js';

const marks = {
  'utf-8': Buffer.from([0xef, 0xbb, 0xbf]),
  'utf-16le': Buffer.from([0xff, 0xfe]),
  'utf-16be': Buffer.from([0xfe, 0xff]),
};
type UnicodeEncoding = keyof typeof marks;
type TextFile = { text: string; encoding: TextEncoding; bom: Buffer };
const unicode = tableKeys(marks);
const legacy = tableKeys(textEncodings).filter(encoding => !Object.hasOwn(marks, encoding));
const empty = Buffer.alloc(0);

function marked(buffer: Buffer): UnicodeEncoding | undefined {
  return unicode.find(encoding => buffer.subarray(0, marks[encoding].length).equals(marks[encoding]));
}

function unmarkedUtf16(buffer: Buffer): UnicodeEncoding | undefined {
  const length = Math.min(buffer.length, 4096) & ~1;
  if (length < 4) return;
  let even = 0;
  let odd = 0;
  for (let index = 0; index < length; index += 2) {
    if (buffer[index] === 0) even++;
    if (buffer[index + 1] === 0) odd++;
  }
  if (odd >= length * 0.18 && even <= length * 0.02) return 'utf-16le';
  if (even >= length * 0.18 && odd <= length * 0.02) return 'utf-16be';
  return undefined;
}

export function binaryTextSample(buffer: Buffer): boolean {
  if (marked(buffer) || unmarkedUtf16(buffer)) return false;
  if (buffer.includes(0)) return true;
  let controls = 0;
  for (const byte of buffer) if (byte < 32 && ![9, 10, 12, 13, 27].includes(byte)) controls++;
  return controls > 1 && controls >= buffer.length * 0.05;
}

function tryDecode(buffer: Buffer, encoding: TextEncoding, prefix = empty): TextFile | undefined {
  const data = buffer.subarray(prefix.length);
  try {
    const text = Object.hasOwn(marks, encoding)
      ? new TextDecoder(encoding, { fatal: true, ignoreBOM: true }).decode(data)
      : iconv.decode(data, encoding, { stripBOM: false });
    if (text.includes('\0')) return;
    if (!Object.hasOwn(marks, encoding) && !iconv.encode(text, encoding).equals(data)) return;
    return { text, encoding, bom: prefix };
  } catch { return undefined }
}

const chineseWords = new Intl.Segmenter('zh', { granularity: 'word' });

function plausibility(text: string, encoding: TextEncoding): number {
  const chinese = encoding === 'gb18030' || encoding === 'gbk' || encoding === 'big5';
  const japanese = encoding === 'shift_jis' || encoding === 'euc-jp';
  const korean = encoding === 'euc-kr';
  let score = 0;
  let length = 0;
  for (const character of text) {
    length++;
    if (/[\u3041-\u3096\u30a1-\u30fa]/u.test(character)) score += japanese ? 5 : -4;
    else if (/[\uac00-\ud7a3]/u.test(character)) score += korean ? 7 : -4;
    else if (/\p{Script=Han}/u.test(character)) score += korean ? 1 : 4;
    else if (/[\u3131-\u318e]/u.test(character)) score -= 5;
    else if (/[\u0080-\u009f\uFFFD]/u.test(character)) score -= 35;
    else if (/[ÃÂÐÎÑÞØÙÚÛÜÝðþ]/u.test(character)) score -= 3;
    else score += 1;
  }
  if (chinese) for (const part of chineseWords.segment(text)) {
    if (/^\p{Script=Han}{2,}$/u.test(part.segment)) score += part.segment.length * 5;
  }
  return score / Math.max(1, length);
}

export function decoded(buffer: Buffer, choice?: string): TextFile {
  const detected = marked(buffer);
  if (choice !== undefined) {
    const encoding = textEncoding(choice);
    if (!encoding) throw new Error('不支持此文本编码 ' + choice);
    const forced = tryDecode(buffer, encoding, detected === encoding ? marks[detected] : empty);
    if (forced) return forced;
    throw new Error('无法用所选编码读取文件 ' + textEncodings[encoding]);
  }
  if (detected) {
    const value = tryDecode(buffer, detected, marks[detected]);
    if (value) return value;
  } else {
    const utf8 = tryDecode(buffer, 'utf-8');
    if (utf8) return utf8;
    const utf16 = unmarkedUtf16(buffer);
    const value = utf16 && tryDecode(buffer, utf16);
    if (value) return value;
    const sample = buffer.subarray(0, 16_384);
    if (!binaryTextSample(sample)) {
      const confidence = new Map(analyse(sample).map(guess => [textEncoding(guess.name), guess.confidence]));
      const candidates = legacy.map(encoding => {
        // The sample can end inside a multibyte character.
        const text = iconv.decode(sample, encoding).replace(/\uFFFD$/u, '');
        const likelihood = confidence.get(encoding) ?? 0;
        return { encoding, score: plausibility(text, encoding) + likelihood / (likelihood >= 60 ? 15 : 50) };
      }).sort((left, right) => right.score - left.score);
      for (const candidate of candidates) {
        if (candidate.score < 0.3) break;
        const value = tryDecode(buffer, candidate.encoding);
        if (value) return value;
      }
    }
  }
  throw new Error('文件不是支持的文本编码，请按文件格式打开');
}

export function encoded(value: string, old?: Buffer, encoding?: string): Buffer {
  const source = old ? decoded(old, encoding) : undefined;
  const original = source?.text ?? '';
  const ending = original.includes('\r\n') ? '\r\n' : original.includes('\r') && !original.includes('\n') ? '\r' : '\n';
  const normalized = value.replace(/\r\n|\r|\n/g, ending);
  const codec = source?.encoding ?? (encoding ? textEncoding(encoding) : 'utf-8');
  if (!codec) throw new Error('不支持此文本编码 ' + encoding);
  const data = iconv.encode(normalized, codec);
  if (iconv.decode(data, codec, { stripBOM: false }) !== normalized) throw new Error('文件内容无法用 ' + textEncodings[codec] + ' 保存');
  return source?.bom.length ? Buffer.concat([source.bom, data]) : data;
}
export function versionOf(buffer: Buffer): string {
  return createHash('sha256').update(buffer).digest('hex');
}
export function utf8Prefix(buffer: Buffer): string {
  return new TextDecoder('utf-8', { ignoreBOM: true }).decode(buffer, { stream: true });
}
export function positive(input: unknown, fallback: number, label: string): number {
  if (input === undefined) return fallback;
  if (typeof input !== 'number' || !Number.isSafeInteger(input) || input < 1) throw new Error(label + '必须是正整数');
  return input;
}

type TextSource = Buffer | ((offset: number) => AsyncIterable<Buffer, void, void>);
type PageCursor = { offset: number; line: number };

function decodeCursor(value: unknown, version: string, size: number): PageCursor {
  if (value === undefined || value === null) return { offset: 0, line: 1 };
  if (typeof value !== 'string' || value.length > 512) throw new Error('无效的文件读取游标');
  let cursor: [string, number, number];
  try {
    cursor = decodeJson(Buffer.from(value, 'base64url').toString('utf8'), data => {
      if (!isList(data) || typeof data[0] !== 'string' || typeof data[1] !== 'number' || typeof data[2] !== 'number')
        throw new Error('无效的文件读取游标');
      return [data[0], data[1], data[2]];
    });
  } catch { throw new Error('无效的文件读取游标') }
  const [source, offset, line] = cursor;
  if (source !== version) throw new Error('文件内容已变化，请重新读取第一页');
  if (!Number.isSafeInteger(offset) || offset < 0 || offset > size || !Number.isSafeInteger(line) || line < 1) {
    throw new Error('无效的文件读取游标');
  }
  return { offset, line };
}

function textUnit(buffer: Buffer, index: number): number {
  const byte = itemAt(buffer, index);
  if (byte === 13) return buffer[index + 1] === 10 ? 2 : 1;
  const width = byte >= 0xc2 && byte <= 0xdf ? 2 : byte >= 0xe0 && byte <= 0xef ? 3 : byte >= 0xf0 && byte <= 0xf4 ? 4 : 1;
  for (let i = index + 1; i < index + width; i++) {
    const continuation = buffer[i];
    if (continuation === undefined || (continuation & 0xc0) !== 0x80) return 1;
  }
  return width;
}

export async function readTextPage(source: TextSource, size: number, version: string, args: Record<string, unknown>,
  signal: AbortSignal, defaultLines = 350): Promise<{ text: string; page: TextPage }> {
  const start = decodeCursor(args.cursor, version, size);
  const fromLine = args.cursor ? start.line : positive(args.from, 1, '起始行');
  const lastLine = fromLine + Math.min(1500, positive(args.lines, defaultLines, '行数')) - 1;
  const maxBytes = Math.max(4, Math.min(16_384, positive(args.maxBytes, 8192, '页字节数')));
  let offset = start.offset;
  let line = start.line;
  let bytes = 0;
  let jsonBytes = 0;
  let pending: Buffer = Buffer.alloc(0);
  const parts: Buffer[] = [];

  function consume(buffer: Buffer, end: number): number {
    let index = 0;
    let first = -1;
    for (; index < end;) {
      const width = textUnit(buffer, index);
      const byte = itemAt(buffer, index);
      if (line >= fromLine) {
        const encoded = byte < 32 ? width * 6 : byte === 34 || byte === 92 ? 2 : Math.max(width, byte >= 128 ? 3 : 1);
        if (line > lastLine || bytes + width > maxBytes || jsonBytes + encoded > 16_384) break;
        if (first < 0) first = index;
        bytes += width;
        jsonBytes += encoded;
      }
      index += width;
      offset += width;
      if (byte === 10 || byte === 13) line++;
    }
    if (first >= 0) parts.push(buffer.subarray(first, index));
    return index;
  }

  const chunks = Buffer.isBuffer(source) ? [source.subarray(start.offset)] : source(start.offset);
  let stopped = false;
  for await (const chunk of chunks) {
    signal.throwIfAborted();
    const buffer = pending.length ? Buffer.concat([pending, chunk]) : chunk;
    const end = Math.max(0, buffer.length - 3);
    const consumed = consume(buffer, end);
    if (consumed < end) { stopped = true; break }
    pending = buffer.subarray(consumed);
  }
  if (!stopped) consume(pending, pending.length);
  signal.throwIfAborted();
  return { text: Buffer.concat(parts).toString('utf8'), page: {
    fromLine, bytes, nextCursor: offset < size ? Buffer.from(JSON.stringify([version, offset, line])).toString('base64url') : null,
  } };
}

type TextFileInfo = { version: string; size: number; lines: number; encoding: TextEncoding; bom: number };

export class TextFileReader {
  private readonly utf8Files = new Map<string, { revision: string; info: TextFileInfo }>();

  constructor(private readonly files: Pick<FileEnvironment, 'statSync' | 'createReadStream' | 'readFileSync'>,
    private readonly checkSample?: (path: string, sample: Buffer) => void) {}

  async read(path: string, args: Record<string, unknown>, encoding: string | undefined, signal: AbortSignal) {
    const file = this.files.statSync(path, { bigint: true });
    if (!file.isFile()) throw new Error('只能读取普通文件');
    const revision = [file.dev, file.ino, file.size, file.mtimeNs, file.ctimeNs].join(':');
    const cached = this.utf8Files.get(path);
    const acceptsUtf8 = encoding === undefined || textEncoding(encoding) === 'utf-8';
    let info = acceptsUtf8 && cached?.revision === revision ? cached.info : undefined;
    let source: TextSource;
    // Validate UTF-8 and compute the editor's save version once per file revision.
    if (!info && acceptsUtf8) {
      info = await this.inspectUtf8(path, Number(file.size), signal);
      if (info) {
        this.utf8Files.delete(path);
        this.utf8Files.set(path, { revision, info });
        if (this.utf8Files.size > 64) evictOldest(this.utf8Files);
      }
    }
    if (info) {
      const bom = info.bom;
      source = start => this.chunks(path, start + bom, signal);
    } else {
      signal.throwIfAborted();
      const bytes = this.files.readFileSync(path);
      this.checkSample?.(path, bytes.subarray(0, 8192));
      const text = decoded(bytes, encoding);
      source = Buffer.from(text.text);
      let lines = 1;
      for (const _ of text.text.matchAll(/\r\n|\r|\n/gu)) lines++;
      info = { version: versionOf(bytes), size: source.length, lines, encoding: text.encoding, bom: text.bom.length };
    }
    const binding = versionOf(Buffer.from(JSON.stringify([path, info.version, info.encoding])));
    const page = await readTextPage(source, info.size, binding, args, signal);
    const latest = this.files.statSync(path, { bigint: true });
    if (revision !== [latest.dev, latest.ino, latest.size, latest.mtimeNs, latest.ctimeNs].join(':')) {
      throw new Error('文件内容已变化，请重新读取第一页');
    }
    return { ...page, version: info.version, lines: info.lines, encoding: info.encoding, bom: info.bom > 0 };
  }

  private async *chunks(path: string, start: number, signal: AbortSignal): AsyncGenerator<Buffer, void, void> {
    const stream = this.files.createReadStream(path, { start, signal });
    // Early exits from encoding detection and paged reads destroy the stream
    // before the OS closes its descriptor. A subsequent Windows replace needs both.
    const closed = new Promise<void>(resolve => stream.once('close', resolve));
    try { yield* byteChunks(stream) }
    finally { await closed }
  }

  private async inspectUtf8(path: string, size: number, signal: AbortSignal): Promise<TextFileInfo | undefined> {
    const hash = createHash('sha256');
    const codec = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true });
    let first = true;
    let bom = 0;
    let lines = 1;
    let afterCR = false;
    for await (const chunk of this.chunks(path, 0, signal)) {
      if (first) {
        this.checkSample?.(path, chunk.subarray(0, 8192));
        if (marked(chunk) === 'utf-8') bom = marks['utf-8'].length;
        first = false;
      }
      hash.update(chunk);
      try {
        if (codec.decode(chunk, { stream: true }).includes('\0')) return;
      } catch { return }
      for (const byte of chunk) {
        if (byte === 13 || (byte === 10 && !afterCR)) lines++;
        afterCR = byte === 13;
      }
    }
    if (first) this.checkSample?.(path, empty);
    try { codec.decode() } catch { return }
    return { version: hash.digest('hex'), size: size - bom, lines, encoding: 'utf-8', bom };
  }
}
