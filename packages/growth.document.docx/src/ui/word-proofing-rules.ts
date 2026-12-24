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
import type { Caption } from '@mokrew/workbench/ui/values';

export type WordCheck = 'spelling' | 'grammar' | 'spacing';
type Finding = {start:number; length:number; reason:Caption; suggestions:string[]};

// Limit participle suggestions to common transitive verbs with known inflections.
// These are possible corrections, never automatic replacements.
const participles = new Map([
  ['checks','checked'], ['tests','tested'], ['installs','installed'], ['reports','reported'],
  ['closes','closed'], ['reviews','reviewed'], ['repairs','repaired'], ['sends','sent'],
  ['writes','written'], ['takes','taken'], ['makes','made'], ['gives','given'],
  ['moves','moved'], ['uses','used'], ['opens','opened'], ['records','recorded'],
  ['replaces','replaced'], ['updates','updated'], ['confirms','confirmed'], ['connects','connected'],
]);

export function wordLocalChecks(text:string, locale:string, kind:Exclude<WordCheck,'spelling'>) {
  const results:Finding[]=[];
  const add=(match:RegExpMatchArray,reason:Caption,suggestions:string[])=>{
    if(match.index!==undefined)results.push({start:match.index,length:match[0].length,reason,suggestions});
  };
  if (kind==='spacing') {
    for (const m of text.matchAll(/(?<=\S) {2,}(?=[\p{L}\p{N}])/gu))
      add(m,['字词间有连续空格','Repeated spaces between words'],[' ']);
    for (const m of text.matchAll(/(?<=[\p{L}\p{N}]) +[,.;:，。、；：！？]/gu))
      add(m,['标点前有空格','Space before punctuation'],[m[0].slice(-1)]);
  } else if (/^en(?:-|$)/iu.test(locale)) {
    for (const m of text.matchAll(/\b(is|was) +([a-z]+s)\b/giu)) {
      const participle=participles.get(itemAt(m,2).toLowerCase());
      if (participle) add(m,['若表示被动，请用过去分词','Use a participle for the passive voice'],[m[1]+' '+participle]);
    }
    for (const m of text.matchAll(/\b(I|he|she|it|we|you|they) +(am|is|are)\b/giu)) {
      const subject=itemAt(m,1).toLowerCase(),verb=subject==='i'?'am':/^(he|she|it)$/u.test(subject)?'is':'are';
      if (itemAt(m,2).toLowerCase()!==verb) add(m,['主语和动词的人称或数不一致','Subject–verb disagreement'],[m[1]+' '+verb]);
    }
  }
  return results.sort((a,b)=>a.start-b.start).filter((item,i,all)=>!i||item.start>=itemAt(all, i-1).start+itemAt(all, i-1).length);
}
