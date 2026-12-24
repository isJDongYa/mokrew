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
import { wordFieldText, wordFieldValue, type WordFieldElement as Element } from './wordFieldNodes.js';
import type { WordIndexRow } from '@mokrew/docx-shared/reference-entries';

type Node = Element['children'][number];
const element = (n:Node): n is Element => n.kind==='element' && 'name' in n;

// Accept only whole, adjacent body paragraphs. Neither the label before
// the field nor a pair of marks closed before its begin belongs to the cache.
export function readWordIndexCache(body:Element, start:Element, instruction:string) {
  const ns=body.name.namespaceUri;
  const word=(n:Element,name:string) => n.name.namespaceUri===ns && n.name.localName===name;
  const children=(n:Element) => n.children.filter(element);
  const ranges=new Set<string>();
  let depth=0;
  function preceding(n:Element):boolean {
    if (word(n,'fldChar')) {
      const kind=wordFieldValue(n,'fldCharType');
      if (kind==='begin') depth++;
      if (kind==='end') depth--;
      return depth>=0;
    }
    const range=/^(bookmark|perm|commentRange|moveFromRange|moveToRange|customXml\w+Range)(Start|End)$/u.exec(n.name.localName);
    if (range && n.name.namespaceUri===ns) {
      const id=wordFieldValue(n,'id');
      if (!id) return false;
      const key=range[1]+':'+id;
      if (range[2]==='End') return ranges.delete(key);
      if (ranges.has(key)) return false;
      ranges.add(key);
    }
    return children(n).every(preceding);
  }
  function properties(n:Element):boolean {
    return n.name.namespaceUri===ns &&
      !/(?:Change|RangeStart|RangeEnd)$/u.test(n.name.localName) &&
      !/^(?:sectPr|ins|del|moveFrom|moveTo|fldChar|bookmarkStart|bookmarkEnd|permStart|permEnd)$/u.test(n.name.localName) &&
      children(n).every(properties);
  }
  function content(n:Element,props:string) {
    const items=children(n);
    if (items[0] && word(items[0],props)) {
      if (!properties(items[0])) return [];
      items.shift();
    }
    return items;
  }
  const rows:Element[][]=[];
  let begin:Element|undefined;
  let code='', started=false, separated=false;
  for (const p of body.children) {
    if (!element(p)) continue;
    if (!started && p!==start) {
      if (!preceding(p)) return;
      continue;
    }
    started=true;
    if (!word(p,'p')) return;
    const runs=content(p,'pPr');
    if (!runs.length) return;
    const texts:Element[]=[];
    for (const [i,r] of runs.entries()) {
      if (p===start && !begin && (word(r,'bookmarkStart') || word(r,'bookmarkEnd'))) {
        if (!preceding(r)) return;
        continue;
      }
      if (!word(r,'r')) return;
      const parts=content(r,'rPr');
      if (parts.length!==1 || children(itemAt(parts, 0)).length) return;
      const part=itemAt(parts, 0);
      const type=word(part,'fldChar') ? wordFieldValue(part,'fldCharType') : undefined;
      if (p===start) {
        if (!begin) {
          if (word(part,'t')) continue;
          if (type!=='begin' || depth || ranges.size || !/^(?:0|off|false)$/iu.test(wordFieldValue(part,'fldLock')??'0')) return;
          begin=part;
        } else if (word(part,'instrText')) code+=wordFieldText(part);
        else if (type==='separate' && i===runs.length-1 && code.trim()===instruction) separated=true;
        else return;
      } else if (type==='end') {
        if (runs.length!==1 || !rows.length || !begin) return;
        return {begin,end:p,rows};
      } else {
        if (!word(part,'t') || !wordFieldText(part)) return;
        texts.push(part);
      }
    }
    if (p===start) {
      if (!separated) return;
    } else rows.push(texts);
  }
  return undefined;
}

export type WordIndexPatch = Readonly<{row:number; run:number; from:string; to:string}>;

// Keep the existing paragraph and character formatting. A styled label
// cannot trade places with a page reference or move into a different run.
export function matchWordIndexRows(saved:readonly string[][], computed:readonly WordIndexRow[]) {
  if (!saved.length || saved.length!==computed.length) return;
  const edits:WordIndexPatch[]=[], lines:string[]=[];
  for (const [row,old] of saved.entries()) {
    const {indent,label,suffix}=itemAt(computed, row);
    const title=indent && itemAt(old, 0).startsWith(indent) ? indent+label : label;
    const line=title+suffix.join('');
    if (/[\x00-\x1f]/u.test(line)) return;
    const next=old.length===1 ? [line] : old.length===2 ? [title,suffix.join('')] : [title,...suffix];
    if (old.length!==next.length || next.some(part=>!part)) return;
    if (old.length>1 && old[0]!==title) return;
    for (const [run,from] of old.entries()) {
      const to=itemAt(next, run);
      if (from!==to) edits.push(Object.freeze({row,run,from,to}));
    }
    lines.push(line);
  }
  const result='\n'+lines.join('\n')+'\n';
  if (result.length<=100_000) return {result,indexEdits:Object.freeze(edits)};
  return undefined;
}
