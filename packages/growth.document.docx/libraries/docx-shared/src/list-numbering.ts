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
import { cjkListCounter, pageNumberText } from './note-numbering.js';

// MS-DOCX §2.4 identifies sequences by their sample values, not by the
// alphabet to repeat. Keep the author's token intact on the source level.
const examples = new Map<string,string>([
  ['A','upperLetter'], ['a','lowerLetter'], ['I','upperRoman'], ['i','lowerRoman'],
  ['','none'], ['1','decimal'], ['01,02,03,...','decimalZero'], ['１,２,３,...','decimalFullWidth'],
  ['①,②,③,...','decimalEnclosedCircle'], ['⑴,⑵,⑶,...','decimalEnclosedParen'],
  ['⒈,⒉,⒊,...','decimalEnclosedFullstop'], ['㈠,㈡,㈢,...','ideographEnclosedCircle'],
  ['一,十,一○○(简),...','chineseCounting'], ['一,十,一百(简),...','chineseCountingThousand'],
  ['壹,贰,叁,...','chineseLegalSimplified'], ['壹,貳,參,...','ideographLegalTraditional'],
  ['一,十,一○○(繁),...','taiwaneseCounting'], ['一,十,一百(繁),...','taiwaneseCountingThousand'],
  ['一,一○,一○○(繁),...','taiwaneseDigital'], ['一,一〇,一〇〇,...','ideographDigital'],
  ['一,二,三,...','japaneseCounting'], ['甲,乙,丙,...','ideographTraditional'],
  ['子,丑,寅,...','ideographZodiac'], ['甲子,乙丑,丙寅,...','ideographZodiacTraditional'],
  ['१,२,३,...','hindiNumbers'], ['๑,๒,๓,...','thaiNumbers'], ['1,A,B,...','hex'],
  ['- 1 -,- 2 -,- 3 -,...','numberInDash'], ['*,†,‡,...','chicago'],
]);

const alphabets = new Map<string,string>([
  ['A,Ç,Ĝ,...','ABCÇDEFGĞHIİJKLMNOÖPRSŞTUÜVYZ'],
  ['a,ç,ĝ,...','abcçdefgğhıijklmnoöprsştuüvyz'],
  ['А,Й,К,...','АБВГДЕЖЗИЙКЛМНОПРСТУФХЦЧШЩЪЮЯ'],
  ['а,й,к,...','абвгдежзийклмнопрстуфхцчшщъюя'],
]);

function repeated(value:number, sequence:string):string {
  const count = Math.ceil(value / sequence.length);
  return count > 0 && count <= 4096 ? sequence.charAt((value - 1) % sequence.length).repeat(count) : String(value);
}

function greek(value:number, lower:boolean):string {
  if (value < 1) return String(value);
  const number = (value - 1) % 9999 + 1;
  const units = ['', 'Α','Β','Γ','Δ','Ε','ΣΤ','Ζ','Η','Θ'];
  const text = (number >= 1000 ? ',' + units[Math.floor(number / 1000)] : '')
    + 'ΡΣΤΥΦΧΨΩϠ'.charAt(Math.floor(number / 100) % 10 - 1)
    + 'ΙΚΛΜΝΞΟΠϞ'.charAt(Math.floor(number / 10) % 10 - 1) + units[number % 10];
  // Lowercase sigma here always denotes a digit, even at the end.
  return lower ? text.toLowerCase().replaceAll('ς','σ') : text;
}

const digits = new Map<string,string>([
  ['ideographDigital','〇一二三四五六七八九'], ['taiwaneseDigital','○一二三四五六七八九'],
  ['hindiNumbers','०१२३४५६७८९'], ['thaiNumbers','๐๑๒๓๔๕๖๗๘๙'],
]);
const stems = '甲乙丙丁戊己庚辛壬癸';
const branches = '子丑寅卯辰巳午未申酉戌亥';

export function formatListCounter(value:number, format:string, customFormat?:string):string {
  if (!Number.isSafeInteger(value) || value < 0) return String(value);
  if (format === 'custom' && customFormat !== undefined) {
    const pattern = customFormat.trim().replace(/,\s*/gu, ',').replace(/…$/u, '...');
    const alphabet = alphabets.get(pattern);
    if (alphabet) return repeated(value, alphabet);
    if (pattern === 'Α,Β,Γ,...' || pattern === 'α,β,γ,...') return greek(value, pattern.startsWith('α'));
    const numeric = pattern.split(',').filter(token=>token!=='...');
    const first=numeric[0];
    if (first!==undefined && first.length <= 4096 && numeric.every((token,index)=>
      /^0*\d+$/u.test(token) && Number(token)===index+1))
      return String(value).padStart(first.length,'0');
    format = examples.get(pattern) ?? 'decimal';
  }
  const symbols = digits.get(format);
  if (symbols) return String(value).replace(/\d/gu, digit => symbols.charAt(Number(digit)));
  if (format === 'hex') return value.toString(16).toUpperCase();
  if (format === 'chicago') return repeated(value, '*†‡§');
  if (value > 0) {
    if (format === 'ideographTraditional') return stems.charAt((value-1)%10);
    if (format === 'ideographZodiac') return branches.charAt((value-1)%12);
    if (format === 'ideographZodiacTraditional') return stems.charAt((value-1)%10) + branches.charAt((value-1)%12);
    if (format === 'ideographEnclosedCircle' && value <= 10) return String.fromCodePoint(0x321f + value);
    if (format === 'decimalEnclosedCircleChinese' && value <= 10) return String.fromCodePoint(0x245f + value);
    if (format === 'decimalEnclosedParen' && value <= 20) return String.fromCodePoint(0x2473 + value);
    if (format === 'decimalEnclosedFullstop' && value <= 20) return String.fromCodePoint(0x2487 + value);
  }
  if (['chineseCounting', 'chineseCountingThousand', 'chineseLegalSimplified', 'taiwaneseCounting',
      'taiwaneseCountingThousand', 'ideographLegalTraditional', 'japaneseCounting'].includes(format))
    return cjkListCounter(value,format);
  return pageNumberText(value,format);
}
