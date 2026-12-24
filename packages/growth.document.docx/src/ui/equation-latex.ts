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
import { readUnicodeMath,formatUnicodeMath,type MathSequence } from '@mokrew/document/opc/ooxml/unicode-math';

// Only expose structures that survive the native → UnicodeMath → LaTeX round trip.
function toLatex(items:MathSequence):string {
  return items.map(item=>{
    switch(item.kind) {
      case 'text':
        if (/[{}\\^_/%$#&\s]/u.test(item.value)) throw new Error();
        return item.value;
      case 'fraction':return '\\frac{'+toLatex(item.numerator)+'}{'+toLatex(item.denominator)+'}';
      case 'root':if (!item.degree) return '\\sqrt{'+toLatex(item.radicand)+'}';break;
      case 'script':if (!item.pre) return '{'+toLatex(item.base)+'}'+(item.sub?'_{'+toLatex(item.sub)+'}':'')+(item.sup?'^{'+toLatex(item.sup)+'}':'');break;
      case 'fence': if (item.open!=='{') return item.open+toLatex(item.body)+item.close;break;
    }
    throw new Error();
  }).join('');
}

export function unicodeFromLatex(value:string) {
  if (!value.trim() || value.length>4096 || /[%$#&/"]/u.test(value)) throw new Error();
  let pos=0;
  const group=(depth:number):string=>{
    if (value[pos++]!=='{' || depth>32) throw new Error();
    let text='';
    while (pos<value.length && value[pos]!=='}') text+=term(depth);
    if (value[pos++]!=='}') throw new Error();
    return text||'□';
  };
  function term(depth:number):string {
    if (value.startsWith('\\frac',pos)) {
      pos+=5;
      return '('+group(depth+1)+')/('+group(depth+1)+')';
    }
    if (value.startsWith('\\sqrt',pos)) {pos+=5;return '√('+group(depth+1)+')'}
    if (value[pos]==='{') return '('+group(depth+1)+')';
    if (value[pos]==='}' || value[pos]==='\\') throw new Error();
    const char=value.charAt(pos++);
    return /\s/u.test(char)?'':char;
  }
  let result='';
  while (pos<value.length) result+=term(0);
  return formatUnicodeMath(readUnicodeMath(result));
}

export function latexFromUnicode(original:string) {
  const sequence = readUnicodeMath(original);
  const latex = toLatex(sequence);
  if (unicodeFromLatex(latex) !== formatUnicodeMath(sequence)) throw new Error('Lossless conversion is unavailable');
  return latex;
}
