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
import {isList} from '../spreadsheet/array.js';

/** One-based offsets after Unicode code points. Identical for preview and commit. */
export function fixedWidthColumns(breaks:unknown):(source:string)=>string[] {
  const invalid=()=>new RangeError('Specify unique, increasing column breaks from 1 to 32767');
  if(!isList(breaks)||breaks.length>16383)throw invalid();
  const offsets=[0];
  let last=0;
  for(const n of breaks){
    if(typeof n!=='number'||!Number.isInteger(n)||n<=last||n>32767)throw invalid();
    offsets.push(n);
    last=n;
  }
  return source=>{
    const glyphs=Array.from(source);
    return offsets.map((start,i)=>glyphs.slice(start,offsets[i+1]).join(''));
  };
}
