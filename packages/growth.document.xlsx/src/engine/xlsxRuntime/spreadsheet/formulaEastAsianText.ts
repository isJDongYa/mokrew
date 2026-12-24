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
type Operands = ReadonlyArray<string | number | boolean | null | undefined>;
type Result = { kind: 'text'; value: string } | { kind: 'number'; value: number } | { kind: 'error'; code: '#VALUE!' };
type ByteCharacter = { character: string; offset: number; width: number };

export const eastAsianTextFunctions = new Set(['ASC', 'WIDECHAR', 'JIS', 'DBCS', 'FINDB', 'SEARCHB', 'LENB', 'LEFTB', 'MIDB', 'RIGHTB', 'REPLACEB']);
const halfKatakana = new Map<string, string>();
for (let code = 0xff61; code <= 0xff9f; code++) {
  const half = String.fromCharCode(code);
  halfKatakana.set(half.normalize('NFKC'), half);
  for (const mark of ['\uff9e', '\uff9f']) {
    const joined = (half + mark).normalize('NFKC');
    if (Array.from(joined).length === 1) halfKatakana.set(joined, half + mark);
  }
}

function halfWidth(input: string): string {
  return input.replace(/[\u3000\uff01-\uff5e\u3001-\u30ff]/gu, character => {
    if (character === '\u3000') return ' ';
    const code = character.codePointAt(0) ?? NaN;
    return code >= 0xff01 ? String.fromCharCode(code - 0xfee0) : halfKatakana.get(character) ?? character;
  });
}

function fullWidth(input: string): string {
  return input.replace(/[\uff61-\uff9d][\uff9e\uff9f]?|[\uff9e\uff9f]|[ -~]/gu, character => {
    if (character === ' ') return '\u3000';
    const code = character.codePointAt(0) ?? NaN;
    return code < 0x80 ? String.fromCharCode(code + 0xfee0) : character.normalize('NFKC');
  });
}

function width(character: string): number {
  const code = character.codePointAt(0) ?? NaN;
  return code >= 0x1100 && code <= 0x115f || code >= 0x2e80 && code <= 0xa4cf
    || code >= 0xac00 && code <= 0xd7a3 || code >= 0xf900 && code <= 0xfaff
    || code >= 0xfe10 && code <= 0xfe6f || code >= 0xff01 && code <= 0xff60
    || code >= 0xffe0 && code <= 0xffe6 || code >= 0x20000 && code <= 0x3fffd ? 2 : 1;
}
function byteLength(text: string): number {
  let length = 0;
  for (const character of text) length += width(character);
  return length;
}

function byteCharacters(text: string): ByteCharacter[] {
  let offset = 0;
  return Array.from(text, character => {
    const entry = { character, offset, width: width(character) };
    offset += entry.width;
    return entry;
  });
}

function byteSlice(characters: readonly ByteCharacter[], from: number, to = Infinity): string {
  let result = '';
  for (const { character, offset, width } of characters) {
    if (offset >= to) break;
    const intersection = Math.min(offset + width, to) - Math.max(offset, from);
    if (intersection > 0) result += intersection === width ? character : ' ';
  }
  return result;
}

const text = (value: string): Result => ({ kind: 'text', value });
const number = (value: number): Result => ({ kind: 'number', value });
const invalid = (): Result => ({ kind: 'error', code: '#VALUE!' });
const stringValue = (value: Operands[number]): string => typeof value === 'boolean' ? value ? 'TRUE' : 'FALSE' : String(value ?? '');
function offsetValue(value: Operands[number], missing = -1): number {
  if (value === undefined) return missing;
  if (typeof value === 'string' && !value.trim()) return -1;
  const number = Number(value);
  return Number.isFinite(number) ? Math.trunc(number) : -1;
}
function findByte(name: string, operands: Operands, searchPattern: (source: string) => RegExp): Result {
  if (operands.length < 2 || operands.length > 3) return invalid();
  const needle = stringValue(operands[0]);
  const target = stringValue(operands[1]);
  const start = offsetValue(operands[2], 1);
  const length = byteLength(target);
  if (start < 1 || start > length + 1) return invalid();
  if (!needle) return number(start);
  const characters = byteCharacters(target);
  const index = characters.findIndex(item => item.offset >= start - 1);
  if (index < 0) return invalid();
  const suffix = characters.slice(index).map(item => item.character).join('');
  const at = name === 'FINDB' ? suffix.indexOf(needle) : searchPattern(needle).exec(suffix)?.index ?? -1;
  return at < 0 ? invalid() : number(itemAt(characters, index).offset + byteLength(suffix.slice(0, at)) + 1);
}

export function evaluateXlsxEastAsianText(name: string, operands: Operands, searchPattern: (source: string) => RegExp): Result {
  const source = stringValue(operands[0]);
  if (name === 'ASC' || name === 'WIDECHAR' || name === 'JIS' || name === 'DBCS' || name === 'LENB') {
    if (operands.length !== 1) return invalid();
    if (name === 'LENB') return number(byteLength(source));
    return text(name === 'ASC' ? halfWidth(source) : fullWidth(source));
  }
  if (name === 'FINDB' || name === 'SEARCHB') return findByte(name, operands, searchPattern);
  if (name === 'LEFTB' || name === 'RIGHTB') {
    if (!operands.length || operands.length > 2) return invalid();
    const count = offsetValue(operands[1], 1);
    if (count < 0) return invalid();
    const characters = byteCharacters(source);
    return text(name === 'LEFTB' ? byteSlice(characters, 0, count)
      : byteSlice(characters, Math.max(0, byteLength(source) - count)));
  }
  const replace = name === 'REPLACEB';
  if (operands.length !== (replace ? 4 : 3)) return invalid();
  const offset = offsetValue(operands[1]) - 1;
  const count = offsetValue(operands[2]);
  if (offset < 0 || count < 0) return invalid();
  const characters = byteCharacters(source);
  const result = replace
    ? byteSlice(characters, 0, offset) + stringValue(operands[3]) + byteSlice(characters, offset + count)
    : byteSlice(characters, offset, offset + count);
  return result.length <= 32_767 ? text(result) : invalid();
}
