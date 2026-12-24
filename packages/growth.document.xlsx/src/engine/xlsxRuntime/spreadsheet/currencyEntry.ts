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
import { evaluateXlsxNumberFormat, parseXlsxNumberFormat, xlsxNumberFormatLocale } from './numberFormat.js';

type FormatToken = { kind:string; value?:string; currency?:string };
type CurrencySection = { index:number; kind:string; locale?:{localeId?:string}; tokens:readonly FormatToken[] };
const codes=new Set(Intl.supportedValuesOf('currency'));

function normalize(value:string): string {
  return value.normalize('NFKC').replace(/[\u200e\u200f\u061c]/gu,'').replace(/[\u2212]/gu,'-');
}

function currencyAtEnd(value:string,currency:string): string|undefined {
  const display=value.toLocaleUpperCase('en-US');
  const symbol=currency.toLocaleUpperCase('en-US');
  if(display.startsWith(symbol)) return value.slice(currency.length).trim();
  if(display.endsWith(symbol)) return value.slice(0,-currency.length).trim();
}

function readAmount(input:string,currency:string,locale:string): number|undefined {
  const value=normalize(input).trim();
  const accounting=value.startsWith('(')&&value.endsWith(')');
  const body=accounting?value.slice(1,-1).trim():value;
  const sign=body[0]==='-'||body[0]==='+'?body[0]:'';
  const removed=currencyAtEnd((sign?body.slice(1):body).trim(),normalize(currency));
  if(removed===undefined||!removed||accounting&&sign) return;
  const innerSign=removed[0]==='-'||removed[0]==='+'?removed[0]:'';
  if(innerSign&&(sign||accounting)) return;
  let lexical=innerSign?removed.slice(1).trim():removed;
  const intl=new Intl.NumberFormat(locale);
  const digits=new Intl.NumberFormat(locale,{useGrouping:false});
  for(let i=0;i<=9;i++) {
    const glyph=normalize(digits.format(i));
    if(glyph!==String(i)) lexical=lexical.replaceAll(glyph,String(i));
  }
  const parts=intl.formatToParts(1234567890123.5);
  const decimal=normalize(parts.find(part=>part.type==='decimal')?.value??'.');
  const group=normalize(parts.find(part=>part.type==='group')?.value??',');
  const [integer='',fraction,...extra]=lexical.split(decimal);
  if(extra.length||fraction!==undefined&&!/^\d+$/u.test(fraction)) return;
  const groups=integer.split(group);
  if(groups.length>1) {
    const widths=parts.filter(part=>part.type==='integer').map(part=>part.value.length);
    const first=itemAt(groups, 0);
    if(!/^\d+$/u.test(first)||first.length>(widths.at(-2)??3)||groups.slice(1).some((item,index)=>
      !/^\d+$/u.test(item)||item.length!==(index===groups.length-2?(widths.at(-1)??3):(widths.at(-2)??3)))) return;
  } else if(!/^\d*$/u.test(integer)||!integer&&!fraction) return;
  const number=Number(groups.join('')+(fraction===undefined?'':'.'+fraction));
  if(Number.isFinite(number)) return (accounting||sign==='-'||innerSign==='-')?-number:number;
}

export function parseXlsxCurrencyEntry(input:string,format:string,locale:string): number|undefined {
  const model=parseXlsxNumberFormat(format) as { sections:readonly CurrencySection[] };
  for(const section of model.sections.slice(0,3)) {
    if(section.kind!=='number'||section.tokens.some(token=>token.kind==='percent')) continue;
    const symbols=new Set<string>();
    for(const token of section.tokens) {
      const literal=token.kind==='literal'?token.value?.trim():undefined;
      if(token.kind==='locale'&&token.currency) symbols.add(token.currency);
      if(literal&&(codes.has(literal)||/^[\p{L}]{0,3}\p{Sc}[\p{L}]{0,3}$/u.test(literal))) symbols.add(literal);
    }
    const numberLocale=xlsxNumberFormatLocale(section.locale?.localeId)??locale;
    for(const symbol of symbols) {
      const result=readAmount(input,symbol,numberLocale);
      if(result!==undefined&&evaluateXlsxNumberFormat(result,format).sectionIndex===section.index) return result;
    }
  }
}
