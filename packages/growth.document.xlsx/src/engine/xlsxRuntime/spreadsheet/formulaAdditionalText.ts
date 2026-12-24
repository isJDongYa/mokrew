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
import { parseDateText } from './formulaCalendar.js';
import type { DateSystem } from './formulaCalendar.js';
import { roundXlsxDecimal } from './formulaMath.js';

type Operand = string | number | boolean | null | undefined;
type TextResult = { kind: 'text'; value: string } | { kind: 'number'; value: number }
  | { kind: 'error'; code: '#VALUE!' | '#NUM!' };

const maxCellText = 32_767;
const makeText = (value: string): TextResult => ({ kind: 'text', value });
const makeNumber = (value: number): TextResult => ({ kind: 'number', value });
const invalid = (): TextResult => ({ kind: 'error', code: '#VALUE!' });
const badNumber = (): TextResult => ({ kind: 'error', code: '#NUM!' });
const asText = (value: Operand): string => typeof value === 'boolean' ? value ? 'TRUE' : 'FALSE' : String(value ?? '');
const textFunctions = new Set(['CHAR', 'CODE', 'CLEAN', 'PROPER', 'REPT', 'FIXED', 'DOLLAR', 'RMB', 'USDOLLAR', 'VALUE', 'BAHTTEXT', 'ROMAN']);
const macRoman = new TextDecoder('macintosh');
const characterSet = Array.from({ length: 256 }, (_, byte) => process.platform === 'darwin'
  ? macRoman.decode(Uint8Array.of(byte)) : String.fromCharCode(byte));

export function isAdditionalXlsxTextFunction(name: string): boolean {
  return textFunctions.has(name);
}

function asNumber(value: Operand): number | undefined {
  if (value === undefined || typeof value === 'string' && !value.trim()) return undefined;
  const number = Number(value);
  return Number.isFinite(number) ? number : undefined;
}

function formattedNumber(name: string, operands: Operand[], locale?: string): TextResult {
  const [value, decimals, suppressGrouping] = operands;
  const fixed = name === 'FIXED';
  if (!operands.length || operands.length > (fixed ? 3 : 2)) return invalid();
  const number = asNumber(value);
  const precision = decimals === undefined ? 2 : asNumber(decimals);
  if (number === undefined || precision === undefined) return invalid();
  const places = Math.trunc(precision);
  if (places >= maxCellText) return invalid();
  if (typeof suppressGrouping === 'string' && !/^(?:true|false)$/iu.test(suppressGrouping)) return invalid();
  const group = !(typeof suppressGrouping === 'string' ? suppressGrouping.toUpperCase() === 'TRUE' : suppressGrouping);
  const rounded = roundXlsxDecimal(number, places);
  const boundedPrecision = Math.max(0, Math.min(places, 100));
  if (!Number.isFinite(rounded)) return badNumber();
  let rendered: string;
  try {
    rendered = new Intl.NumberFormat(fixed && locale ? locale : 'en-US', { useGrouping: !fixed || group,
      numberingSystem: 'latn', minimumFractionDigits: boundedPrecision, maximumFractionDigits: boundedPrecision }).format(Math.abs(rounded));
  } catch { return invalid(); }
  const magnitude = rendered + '0'.repeat(Math.max(0, places - boundedPrecision));
  const yuan = name === 'RMB' || name === 'DOLLAR' && /^zh(?:-Hans)?(?:-CN)?$/iu.test(locale ?? Intl.NumberFormat().resolvedOptions().locale);
  const signed = fixed ? (rounded < 0 ? '-' + magnitude : magnitude)
    : yuan ? (rounded < 0 ? '￥-' : '￥') + magnitude
    : rounded < 0 ? '($' + magnitude + ')' : '$' + magnitude;
  return signed.length <= maxCellText ? makeText(signed) : invalid();
}

function valueOperand(operand: Operand, dateSystem: DateSystem, currentYear: () => number, locale?: string): TextResult {
  if (typeof operand === 'number') return makeNumber(operand);
  if (typeof operand !== 'string') return invalid();
  const source = operand.trim();
  let literal = source;
  if (locale) {
    try {
      const parts = new Intl.NumberFormat(locale,{numberingSystem:'latn'}).formatToParts(12345.6);
      const radix = parts.find(item=>item.type==='decimal')?.value ?? '.';
      const group = parts.find(item=>item.type==='group')?.value ?? ',';
      if (radix !== '.' || group !== ',') {
        literal = Array.from(source,c=>c===radix ? '.' : c===group ? ',' : c==='.' || c===',' ? '\u0000' : c).join('');
      }
    } catch { return invalid(); }
  }
  const numeric = /^(\()?([+-])?\s*([$￥¥])?\s*([+-])?((?:(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?)\s*(%)?\s*(\))?$/iu.exec(literal);
  if (numeric) {
    const [, left, sign, currency, afterCurrency, amount, percent, right] = numeric;
    if (amount===undefined || Boolean(left) !== Boolean(right) || left && (sign || afterCurrency) || sign && afterCurrency
        || afterCurrency && !currency || percent && currency) return invalid();
    const n = Number(amount.replaceAll(',', '')) * (left || (sign ?? afterCurrency) === '-' ? -1 : 1) / (percent ? 100 : 1);
    return Number.isFinite(n) ? makeNumber(n) : badNumber();
  }
  const date = parseDateText(source, dateSystem, currentYear);
  return date === undefined ? invalid() : makeNumber(date);
}

const romanSymbols = ['M', 'D', 'C', 'L', 'X', 'V', 'I'];
const romanNumbers = [1000, 500, 100, 50, 10, 5, 1];
export function roman(value: number, mode: number): string {
  let remaining = Math.trunc(value);
  let result = '';
  for (let index = 0; index < romanNumbers.length; index++) {
    const major = itemAt(romanNumbers, index);
    while (remaining >= major) {
      result += romanSymbols[index];
      remaining -= major;
    }
    const regular = index + (index % 2 ? 1 : 2);
    if (regular >= romanNumbers.length) continue;
    let minor = Math.min(regular + mode, romanNumbers.length - 1);
    while (minor > regular && remaining < major - itemAt(romanNumbers, minor)) minor--;
    const difference = major - itemAt(romanNumbers, minor);
    if (remaining >= difference) {
      result += itemAt(romanSymbols, minor) + itemAt(romanSymbols, index);
      remaining -= difference;
    }
  }
  return result;
}

const thaiDigits = ['ศูนย์', 'หนึ่ง', 'สอง', 'สาม', 'สี่', 'ห้า', 'หก', 'เจ็ด', 'แปด', 'เก้า'];
const thaiPlaces = ['', 'สิบ', 'ร้อย', 'พัน', 'หมื่น', 'แสน'];
function thaiAmount(digits: string): string {
  let result = '';
  const significant = digits.replace(/^0+/u, '');
  for (let index = 0; index < significant.length; index++) {
    const digit = Number(significant[index]);
    const place = significant.length - index - 1;
    if (place === 0 && digit === 1 && index > 0) result += 'เอ็ด';
    else if (place === 1 && digit === 1) result += 'สิบ';
    else if (place === 1 && digit === 2) result += 'ยี่สิบ';
    else if (digit) result += itemAt(thaiDigits, digit) + itemAt(thaiPlaces, place);
  }
  return result;
}

function baht(value: number): string {
  const rounded = roundXlsxDecimal(value, 2);
  const [integer = '0', cents = '00'] = new Intl.NumberFormat('en-US', { useGrouping: false, minimumFractionDigits: 2,
    maximumFractionDigits: 2 }).format(Math.abs(rounded)).split('.');
  const groups = integer.match(/^\d{1,6}(?=(?:\d{6})*$)|\d{6}/gu) ?? [];
  const whole = groups.map(thaiAmount).join('ล้าน');
  const satang = thaiAmount(cents);
  return (rounded < 0 ? 'ลบ' : '') + (Number(integer) || !satang ? (whole || thaiDigits[0]) + 'บาท' : '')
    + (satang ? satang + 'สตางค์' : 'ถ้วน');
}

export function evaluateAdditionalXlsxText(name: string, operands: Operand[], dateSystem: DateSystem,
  currentYear: () => number, locale?: string): TextResult {
  const [first, second] = operands;
  const source = asText(first);
  if (name === 'FIXED' || name === 'DOLLAR' || name === 'USDOLLAR' || name === 'RMB') return formattedNumber(name, operands, locale);
  if (name === 'REPT') {
    const repeats = asNumber(second);
    if (operands.length !== 2 || repeats === undefined || repeats < 0) return invalid();
    const count = Math.trunc(repeats);
    return !source ? makeText('') : source.length * count <= maxCellText ? makeText(source.repeat(count)) : invalid();
  }
  if (name === 'ROMAN') {
    const n = asNumber(first);
    const mode = second === undefined || second === true ? 0 : second === false ? 4 : asNumber(second);
    return !operands.length || operands.length > 2 || n === undefined || n < 0 || n > 3999
      || mode === undefined || !Number.isInteger(mode) || mode < 0 || mode > 4 ? invalid() : makeText(roman(n, mode));
  }
  if (operands.length !== 1) return invalid();
  if (name === 'VALUE') return valueOperand(first, dateSystem, currentYear, locale);
  if (name === 'CLEAN') return makeText(source.replace(/[\u0000-\u001f]/gu, ''));
  if (name === 'PROPER') return makeText(source.replace(/\p{L}+/gu, word => {
    const [initial = '', ...tail] = Array.from(word);
    return initial.toLocaleUpperCase('und') + tail.join('').toLocaleLowerCase('und');
  }));
  if (name === 'CODE') {
    const index = characterSet.indexOf(source[0] ?? '');
    return index < 0 ? invalid() : makeNumber(index);
  }
  const numeric = asNumber(first);
  if (numeric === undefined) return invalid();
  if (name === 'BAHTTEXT') return makeText(baht(numeric));
  const index = Math.trunc(numeric);
  return index < 1 || index > 255 ? invalid() : makeText(itemAt(characterSet, index));
}
