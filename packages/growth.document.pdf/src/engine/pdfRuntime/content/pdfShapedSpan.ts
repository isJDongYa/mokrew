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
import { isList } from '@mokrew/contracts/field-values';
const segments=new Intl.Segmenter('und',{granularity:'grapheme'});

// The keys are untrusted PDF data. Cluster metadata is useful only for a
// complete, gapless partition of the logical string with no split graphemes.
export function pdfShapeMap(text:string,properties:Record<string,unknown>,length:number){
  const {Ranges:ranges,Advance:advance,MokrewShape:version,First:first}=properties;
  if(version!==1 || !text || text.length>4000 || !length || length>8192 ||
    !isList(ranges) || ranges.length!==2*length || typeof advance!=='number' ||
    !Number.isFinite(advance) || !(advance>0 && advance<=1e7) ||
    !isList(first) || first.length!==2 || !first.every(k=>typeof k==='number' && Number.isFinite(k) && Math.abs(k)<=1e7))return;
  const [x,y]:readonly unknown[]=first;
  if(typeof x!=='number'||typeof y!=='number')return;
  const boundaries=new Set(Array.from(segments.segment(text),segment=>segment.index));
  boundaries.add(text.length);
  const clusters:{start:number;end:number;glyphStart:number;glyphEnd:number}[]=[];
  for(let i=0;i<length;i++){
    const start:unknown=ranges[i*2],end:unknown=ranges[i*2+1];
    if(typeof start!=='number' || typeof end!=='number')return;
    if(!boundaries.has(start)||!boundaries.has(end)||end<=start)return;
    const last=clusters.at(-1);
    if(last && last.start===start && last.end===end)last.glyphEnd++;
    else clusters.push({start,end,glyphStart:i,glyphEnd:i+1});
  }
  clusters.sort((a,b)=>a.start-b.start);
  if(clusters.at(-1)?.end!==text.length || clusters.some((c,i)=>c.start!==(clusters[i-1]?.end??0)))return;
  const origin:[number,number]=[x,y];
  return {clusters,advance,first:origin};
}
