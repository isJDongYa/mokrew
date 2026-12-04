import { createHash } from 'node:crypto';
import { analyse } from 'chardet';
import iconv from 'iconv-lite';
import { textEncoding, textEncodings } from './file-encodings.js';
import type { TextEncoding } from './file-encodings.js';

const marks = {
  'utf-8': Buffer.from([0xef, 0xbb, 0xbf]),
  'utf-16le': Buffer.from([0xff, 0xfe]),
  'utf-16be': Buffer.from([0xfe, 0xff]),
};
type UnicodeEncoding = keyof typeof marks;
type TextFile = { text: string; encoding: TextEncoding; bom: Buffer };
const unicode = Object.keys(marks) as UnicodeEncoding[];
const legacy = (Object.keys(textEncodings) as TextEncoding[]).filter(encoding => !Object.hasOwn(marks, encoding));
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
export function positive(input: unknown, fallback: number, label: string): number {
  if (input === undefined) return fallback;
  if (typeof input !== 'number' || !Number.isSafeInteger(input) || input < 1) throw new Error(label + '必须是正整数');
  return input;
}
