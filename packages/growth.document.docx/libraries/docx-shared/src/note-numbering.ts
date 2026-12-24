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
import { object } from './fields.js';
// Shared by the paper renderer and native NOTEREF field evaluation.
type Fields = Record<string, unknown>;

type FootnotePosition = {
  section: Fields;
  page?: number;
};

function properties(owner: Fields, type='footnote'): Fields {
  return object(object(owner.noteNumbering)[type]);
}

export function defaultWordNoteFormat(type: string): string {
  return type === 'endnote' ? 'lowerRoman' : 'decimal';
}

export function wordFootnoteCounter(word: Fields, type='footnote') {
  const defaults = properties(word,type);
  let previous: { position: FootnotePosition; value: number } | undefined;
  return (position: FootnotePosition) => {
    const settings = { ...defaults, ...properties(position.section,type) };
    const start = typeof settings.start === 'number' && Number.isSafeInteger(settings.start) && settings.start >= 0 ? settings.start : 1;
    let value = start;
    if (previous) {
      const newSection = settings.restart === 'eachSect' && position.section !== previous.position.section;
      const newPage = settings.restart === 'eachPage' && position.page !== undefined && position.page !== previous.position.page;
      if (!newSection && !newPage) value = previous.value + 1;
    }
    previous = { position, value };
    return { value, format: settings.format ?? defaultWordNoteFormat(type) };
  };
}

export function wordFootnotesRestartByPage(word: Fields, sections: readonly Fields[]): boolean {
  const defaults = properties(word);
  return sections.some(section => (properties(section).restart ?? defaults.restart) === 'eachPage');
}

export function cjkListCounter(value: number, format: string): string {
  if (!Number.isSafeInteger(value) || value < 0) return String(value);
  // ST_NumberFormat uses individual digits from 100 onward for the plain
  // counting styles. Their Thousand variants continue to emit place names.
  if ((format === 'chineseCounting' || format === 'taiwaneseCounting') && (!value || value >= 100))
    return String(value).replace(/\d/gu, digit => '○一二三四五六七八九'.charAt(Number(digit)));
  if (value >= 1_000_000) return '';
  const simplified = format === 'chineseLegalSimplified';
  const traditional = format === 'ideographLegalTraditional';
  const legal = simplified || traditional;
  const japanese = format === 'japaneseCounting';
  const digits = simplified ? '零壹贰叁肆伍陆柒捌玖' : traditional ? '零壹貳叁肆伍陸柒捌玖' : '零一二三四五六七八九';
  const units = legal ? ['', '拾', '佰', '仟'] : ['', '十', '百', '千'];
  const local = (group: number, omitLeadingOne: boolean, omitZero: boolean) => {
    let output = '';
    let pendingZero = false;
    for (let power = 3; power >= 0; power -= 1) {
      const digit = Math.floor(group / 10 ** power) % 10;
      if (!digit) {
        pendingZero ||= output !== '';
        continue;
      }
      if (pendingZero && !omitZero) output += digits.charAt(0);
      if (!(digit === 1 && (japanese && power > 0 || !output && omitLeadingOne && power === 1))) output += digits[digit];
      output += units[power];
      pendingZero = false;
    }
    return output;
  };
  if (value < 10_000) return local(value, !legal, japanese) || digits.charAt(0);
  const tail = value % 10_000;
  const group = local(Math.floor(value / 10_000), !legal, japanese) + (format.startsWith('chinese') || japanese ? '万' : '萬');
  return !tail ? group : group + (tail < 1000 && !japanese ? digits.charAt(0) : '') + local(tail, false, japanese);
}

export function pageNumberText(value: number, format: unknown): string {
  if (format === 'none') return '';
  if (typeof format==='string' && ['chineseCounting','chineseCountingThousand','chineseLegalSimplified',
    'taiwaneseCounting','taiwaneseCountingThousand','ideographLegalTraditional','japaneseCounting'].includes(format))
    return cjkListCounter(value,format) || String(value);
  if (format === 'decimalFullWidth' || format === 'decimalFullWidth2') return String(value).replace(/[0-9]/gu,n=>String.fromCharCode(0xff10+Number(n)));
  if (format === 'decimalEnclosedCircle' && Number.isInteger(value) && value>=0 && value<=50)
    return String.fromCharCode(value===0?0x24ea:value<=20?0x245f+value:value<=35?0x323c+value:0x328d+value);
  if (format === 'decimalZero') return String(value).padStart(2, '0');
  if (format === 'numberInDash') return '- ' + value + ' -';
  if (value > 0 && value <= 3999) {
    if (format === 'upperLetter' || format === 'lowerLetter') {
      return String.fromCharCode((format === 'upperLetter' ? 65 : 97) + (value - 1) % 26).repeat(Math.ceil(value / 26));
    }
    if (format === 'upperRoman' || format === 'lowerRoman') {
      let roman = '';
      let next = value;
      for (const [amount, letter] of [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'],
        [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']] as const) {
        roman += letter.repeat(Math.floor(next / amount));
        next %= amount;
      }
      return format === 'lowerRoman' ? roman.toLowerCase() : roman;
    }
  }
  return String(value);
}
