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
import { pageNumberText } from './note-numbering.js';

// Word field number pictures can have distinct positive, negative and zero
// sections. A quoted or escaped punctuation mark never starts another section.
export function wordNumberPicture(value:number, mask:string, locale='en-US'):string|undefined {
  if (!Number.isFinite(value) || !mask.length || mask.length > 1024) return;
  type Picture={before:string;pattern:string;after:string};
  const sections:Picture[]=[];
  let section:Picture={before:'',pattern:'',after:''}, quoted=false;
  const literal=(value:string)=>{ if(section.pattern) section.after+=value; else section.before+=value };
  for(let i=0;i<mask.length;i++) {
    const char=mask.charAt(i);
    if(char==='\\') {
      if(++i===mask.length)return;
      literal(mask.charAt(i));
    } else if(char==="'") {
      if(quoted && mask[i+1]==="'") { literal("'"); i++ }
      else quoted=!quoted;
    } else if(quoted) literal(char);
    else if(char===';') {
      if(sections.length===2)return;
      sections.push(section);
      section={before:'',pattern:'',after:''};
    } else if(/[0#,.]/u.test(char)) {
      if(section.after)return;
      section.pattern+=char;
    } else if(/[\s()+%$\-¥￥€£]/u.test(char)) literal(char);
    else return;
  }
  if(quoted)return;
  sections.push(section);
  const separateNegative=value<0 && sections.length>1;
  const selected=sections[separateNegative ? 1 : value===0 && sections.length===3 ? 2 : 0];
  if (!selected) return;
  if (!selected.pattern) return sections.length>1 && selected.before ? selected.before : undefined;
  if (!/^[0#]+(?:,[0#]+)*(?:\.[0#]+)?$/u.test(selected.pattern))return;
  const [integer='',decimals='']=selected.pattern.split('.');
  const digits=Math.max(1,integer.replaceAll(/[^0]/gu,'').length);
  if (digits>21 || decimals.length>20 || integer.length>40)return;
  const formatted=new Intl.NumberFormat(locale,{useGrouping:integer.includes(','),minimumIntegerDigits:digits,
    minimumFractionDigits:decimals.replaceAll('#','').length,maximumFractionDigits:decimals.length}).format(
      separateNegative?Math.abs(value):value);
  return selected.before+formatted+selected.after;
}

function chineseCount(value:number):string|undefined {
  if(!Number.isSafeInteger(value) || Math.abs(value)>=1e12)return;
  if(!value)return '零';
  const digits=String(Math.abs(value));
  let result='',zero=false;
  for(let i=0;i<digits.length;i++) {
    const place=digits.length-i-1, n=Number(digits[i]);
    if(n) {
      if(zero)result+='零';
      if(!(i===0 && n===1 && place%4===1))result+='零一二三四五六七八九'.charAt(n);
      result+=['','十','百','千'][place%4] ?? '';
      zero=false;
    } else zero=true;
    if(place && place%4===0 && Number(digits.slice(Math.max(0,i-3),i+1)))result+=place===8?'亿':'万';
  }
  return (value<0?'负':'')+result;
}

export function wordResultSwitch(result:string, format:string, locale='en-US'):string|undefined {
  const value=Number(result);
  switch(format.toLowerCase()) {
    case 'mergeformat': case 'charformat': case 'arabic':return result;
    case 'upper': return result.toLocaleUpperCase(locale);
    case 'lower': return result.toLocaleLowerCase(locale);
    case 'firstcap': return result.replace(/\p{L}/u,letter=>letter.toLocaleUpperCase(locale));
    case 'caps': return result.replace(/(^|\s)(\p{L})/gu,(_,space:string,letter:string)=>space+letter.toLocaleUpperCase(locale));
    case 'roman':
      if(!Number.isInteger(value)||value<1||value>=4000)return;
      return pageNumberText(value,/^[A-Z]/u.test(format)?'upperRoman':'lowerRoman');
    case 'alphabetic': {
      if(!Number.isSafeInteger(value)||value<1)return;
      let index=value, letters='';
      while(index>0) {
        index--;
        letters=String.fromCharCode(65+index%26)+letters;
        index=Math.trunc(index/26);
      }
      return /^[A-Z]/u.test(format)?letters:letters.toLowerCase();
    }
    case 'zodiac1': case 'zodiac2': {
      if (!Number.isSafeInteger(value)||value<1)return;
      const cycle=format.toLowerCase()==='zodiac1'?'甲乙丙丁戊己庚辛壬癸':'子丑寅卯辰巳午未申酉戌亥';
      return cycle[(value-1)%cycle.length];
    }
    case 'gb1':case 'gb2':case 'gb3':case 'gb4': {
      if(!Number.isSafeInteger(value)||value<1)return;
      const style=format.toLowerCase();
      if(style==='gb4')return value<=10?String.fromCodePoint(0x321f+value):undefined;
      if(style==='gb3')return value<=50?pageNumberText(value,'decimalEnclosedCircle'):undefined;
      if(value<=20)return String.fromCodePoint((style==='gb1'?0x2487:0x2473)+value);
      return;
    }
    case 'chinesenum2':return Number.isSafeInteger(value)?rmb(value)?.replace(/元整$/u,''):undefined;
    case 'chinesenum4':return rmb(value);
    case 'dbnum1': case 'chinesenum1': case 'chinesenum3':return chineseCount(value);
    case 'dbnum2':return rmb(value);
    case 'dbnum3':return Number.isFinite(value) ? pageNumberText(value,'decimalFullWidth') : undefined;
    default:return;
  }
}
function rmb(amount:number):string | undefined {
  const cents = Math.round(Math.abs(amount)*100);
  if (!Number.isSafeInteger(cents) || cents >= 1e14) return;
  const digits = '零壹贰叁肆伍陆柒捌玖';
  const integer = String(Math.floor(cents/100));
  let label = amount<0 ? '负' : '', zero=false;
  for (let n=0;n<integer.length;n++) {
    const i = integer.length - n - 1, digit = Number(integer[n]);
    if (digit) {
      if (zero && n) label+='零';
      label+=digits.charAt(digit) + (['', '拾','佰','仟'][i%4] ?? '');
      zero=false;
    } else zero=true;
    if (i && i%4===0 && Number(integer.slice(Math.max(0,n-3),n+1))) label+=i===8?'亿':'万';
  }
  label+=(integer==='0'?'零':'')+'元';
  const j = Math.floor(cents%100/10), f = cents%10;
  if (!j&&!f) return label+'整';
  if (j) label+=digits.charAt(j)+'角';
  else if (integer!=='0') label+='零';
  if (f) label+=digits.charAt(f)+'分';
  return label;
}
