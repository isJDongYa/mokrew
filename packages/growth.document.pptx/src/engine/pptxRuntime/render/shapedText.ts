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
import { itemAt, isList } from '@mokrew/contracts/field-values';
import type { SKRSContext2D } from '@napi-rs/canvas';
import { pptxGraphemes } from '../ast/textBoundaries.js';

type Point={start:number;x:number;glyph:number;family:string};
type Piece=Readonly<{text:string;width:number;gap?:number}>;
type Line=Readonly<{pieces:readonly Piece[];rtl:boolean;x:number}>;

// Use the current graphics backend's optional shaped-run data. Its offsets are
// UTF-8 byte indices; the document, editor and Agent address UTF-16. Reject a
// partial or incompatible result rather than guessing at cluster boundaries.
type TextBackend = SKRSContext2D & { __debugTextLine?:(text:string)=>string };
function numbers(values:unknown):values is number[] {
  return isList(values) && values.every(value=>typeof value==='number' && Number.isFinite(value));
}

function shapedRun(run:unknown) {
  if (!run || typeof run!=='object' || !('family' in run) || !('x' in run) ||
      !('clusters' in run) || !('glyphs' in run)) return;
  const {family,x,clusters,glyphs}=run;
  if (typeof family!=='string' || !numbers(x) || !numbers(clusters) || !numbers(glyphs) ||
      x.length!==glyphs.length || clusters.length!==x.length) return;
  return {family,x,clusters,glyphs};
}

function shape(ctx:TextBackend,text:string){
  if(!text||text.length>4096)return;
  const inspect=ctx.__debugTextLine;
  if(typeof inspect!=='function')return;
  try{
    const source=inspect.call(ctx,text);
    if(typeof source!=='string'||source.length>1_048_576)return;
    const data:unknown=JSON.parse(source);
    if (!data || typeof data!=='object' || !('width' in data) || !('runs' in data)) return;
    const {width,runs}=data;
    if(typeof width!=='number'||!Number.isFinite(width)||width<=0||!isList(runs))return;
    let offset=0,bytes=0;
    const logical=new Map<number,number>();
    for(const unit of text){
      logical.set(bytes,offset);
      offset+=unit.length;
      bytes+=Buffer.byteLength(unit);
    }
    const points:Point[]=[];
    for(const candidate of runs){
      const run=shapedRun(candidate);
      if (!run) return;
      const {family,x,clusters,glyphs}=run;
      for(const [i,byteOffset] of clusters.entries()){
        const start=logical.get(byteOffset),glyph=glyphs[i];
        const position=x[i];
        if(start===undefined||position===undefined||glyph===undefined||!Number.isSafeInteger(glyph)||glyph<1)return;
        points.push({start,x:position,glyph,family});
      }
    }
    if(!points.length)return;
    return {points,width};
  }catch{return}
}

// Only use the paragraph-wide shape to establish the visual order. Each
// actual run is measured and painted in its own font, size and color below.
export function visualPositions(ctx:SKRSContext2D,line:Line) {
  const offsets:number[]=[];
  let text='';
  for(const piece of line.pieces){
    if(!piece.text||piece.text.includes('\t'))return;
    offsets.push(text.length);
    text+=piece.text;
  }
  ctx.save();
  ctx.font='16px Arial';
  ctx.letterSpacing='0px';
  ctx.direction=line.rtl?'rtl':'ltr';
  const shaped=shape(ctx,text);
  ctx.restore();
  if(!shaped)return;
  const ordered:number[]=[];
  const seen=new Set<number>();
  for(const point of shaped.points.sort((a,b)=>a.x-b.x)){
    let lo=0,hi=offsets.length;
    while(lo+1<hi){
      const m=(lo+hi)>>>1;
      if(itemAt(offsets, m)<=point.start)lo=m;else hi=m;
    }
    if(ordered.at(-1)===lo)continue;
    if(seen.has(lo))return;
    ordered.push(lo);seen.add(lo);
  }
  if(ordered.length!==line.pieces.length)return;
  const positions:number[]=[];
  let x=line.x;
  for(const index of ordered){
    const item=itemAt(line.pieces, index);
    positions[index]=x;
    x+=item.width+(item.gap??0);
  }
  return positions;
}

export function shapedClusters(ctx:SKRSContext2D,piece:Piece) {
  const shaped=shape(ctx,piece.text);
  if(!shaped||Math.abs(shaped.width-piece.width)>.005)return;
  const grapheme=new Map<number,number>();
  for(const {index,segment} of pptxGraphemes.segment(piece.text)) {
    for(let offset=0;offset<segment.length;offset++)grapheme.set(index+offset,index);
  }
  const groups=new Map<number,{x:number;ids:number[];family:string}>();
  for(const point of shaped.points){
    const index=grapheme.get(point.start);
    if(index===undefined)return;
    const value=groups.get(index)??{x:point.x,ids:[],family:point.family};
    if(value.family!==point.family)return;
    value.x=Math.min(point.x,value.x);
    value.ids.push(point.glyph);
    groups.set(index,value);
  }
  const edges=[...groups.values()].map(v=>v.x).sort((a,b)=>a-b);
  if(!groups.has(0)||Math.abs(itemAt(edges, 0))>.005||itemAt(edges, edges.length - 1)>=piece.width||
      edges.some((x,i)=>i>0&&x<=itemAt(edges, i-1)))return;
  const widths=new Map(edges.map((x,i)=>[x,(edges[i+1]??piece.width)-x]));
  const ordered = [...groups].sort(([a], [b]) => a - b);
  return ordered.map(([index, group], i) => {
    return {index,end:ordered[i+1]?.[0]??piece.text.length,left:group.x,width:widths.get(group.x),
      glyphIds:group.ids,family:group.family};
  });
}
