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
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/index';
import { createOfficeMath, parseOfficeMathElement } from '@mokrew/document/opc/ooxml/office-math';
import { formatUnicodeMath, type MathTerm } from './wordUnicodeMath.js';

// EQ uses a regional list separator and its own escaping syntax. Translate
// only complete expressions. An unrecognised option must keep its old cache.
export function wordEquationField(instruction: string) {
  const source=instruction.trim();
  if (source.length>4096 || !/^EQ\s/iu.test(source) || /\p{Cc}/u.test(source)) return;
  const separator=/(?:^|[^\\])(?:\\\\)*;/u.test(source)?';':',';
  let cursor=2, remaining=512, structures=0;
  const space=()=>{while (/\s/u.test(source[cursor]??'')) cursor++};
  function sequence(depth:number): MathTerm[] | undefined {
    if (depth>16) return;
    space();
    const terms:MathTerm[]=[];
    let literal='';
    const flush=()=>{
      if (literal) terms.push({kind:'text',value:literal});
      literal='';
    };
    while (cursor<source.length) {
      const c=source.charAt(cursor);
      if (c===')' || c===separator) break;
      cursor++;
      if (c==='(') return;
      if (c!=='\\') {literal+=c;continue}
      const option=source[cursor++]?.toLowerCase();
      if (!option) return;
      if ('\\(),;'.includes(option)) {literal+=option;continue}
      if (!['f','r','b'].includes(option) || --remaining<0) return;
      space();
      if (source[cursor++]!=='(') return;
      flush();
      const first=sequence(depth+1);
      if (!first) return;
      if (option==='b') {
        if (!first.length) return;
        terms.push({kind:'fence',open:'(',close:')',body:first});
      } else {
        if (source[cursor++]!==separator) return;
        const second=sequence(depth+1);
        if (!second?.length) return;
        if (option==='r') terms.push({kind:'root',radicand:second,...(first.length?{degree:first}:{})});
        else {
          if (!first.length) return;
          terms.push({kind:'fraction',numerator:first,denominator:second});
        }
      }
      if (source[cursor++]!==')') return;
      structures++;
    }
    literal=literal.trimEnd();
    flush();
    return terms;
  }
  const terms=sequence(0);
  if (!terms || !structures || cursor!==source.length) return;
  try {
    const text=formatUnicodeMath(terms);
    const equation=parseOfficeMathElement(createOfficeMath(OOXML_NAMESPACE.math,text));
    return {text,equation};
  } catch {
    // Invalid or oversized UnicodeMath has no lossless display projection.
    return;
  }
}
