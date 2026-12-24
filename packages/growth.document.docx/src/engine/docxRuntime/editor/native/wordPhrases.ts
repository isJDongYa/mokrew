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
// A term may span several styled or annotated text nodes. Match on the joined
// text, then move the node boundaries through each dictionary in turn. Keeping
// one slice per input node also keeps zero-width comment / bookmark markers.
import { itemAt } from '@mokrew/contracts/field-values';
type Dictionary = string | readonly (readonly string[])[];

function compile(group: readonly Dictionary[]) {
  const words = new Map<string,string>();
  const longest = new Map<string,number>();
  for (const dictionary of group) {
    const entries = typeof dictionary === 'string' ? dictionary.split('|') : dictionary;
    for (const entry of entries) {
      const [from,to] = typeof entry === 'string' ? entry.split(' ') : entry;
      if (!from || to === undefined) continue;
      words.set(from,to);
      const key = from.charAt(0);
      longest.set(key,Math.max(longest.get(key) ?? 0, from.length));
    }
  }
  return (parts: string[]): string[] => {
    const source = parts.join('');
    const result = parts.map(()=>'');
    let owner = 0, limit = parts[0]?.length ?? 0;
    for (let start=0; start<source.length;) {
      const size = (source.codePointAt(start) ?? 0) > 0xffff ? 2 : 1;
      let end = Math.min(source.length,start+(longest.get(source.charAt(start)) ?? size));
      let text: string | undefined;
      while (end>=start+size) {
        text = words.get(source.slice(start,end));
        if (text!==undefined) break;
        --end;
      }
      if (text===undefined) {
        end = start+size;
        text = source.slice(start,end);
      }
      while (limit<=start) limit+=itemAt(parts, ++owner).length;
      if (end<=limit) result[owner]+=text;
      else {
        // Proportionally allocate a longer or shorter term by Unicode scalar.
        // The positions stored in the AST and used for slicing are UTF-16.
        const before = Array.from(source.slice(start,end)).length;
        const after = Array.from(text);
        let offset=0;
        while (limit<end) {
          const consumed=Array.from(source.slice(start,limit)).length;
          const edge=Math.round(after.length*consumed/before);
          result[owner]+=after.slice(offset,edge).join('');
          offset=edge;
          limit+=itemAt(parts, ++owner).length;
        }
        result[owner]+=after.slice(offset).join('');
      }
      start=end;
    }
    return result;
  };
}

export function wordPhraseConverter(...groups: readonly Dictionary[][]) {
  const steps = groups.map(compile);
  return (parts: string[]) => steps.reduce((current,step)=>step(current),parts);
}
