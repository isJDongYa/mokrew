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
import { optionalField, itemAt, finite, isList, isObject, strings } from '@mokrew/contracts/field-values';
import { type PdfValue, isPdfRef, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import { createHash } from 'node:crypto';
import { readPdfAgentAst } from './engine/pdfRuntime/document/pdfAgentAst.js';
import { readPdfAstContentStream } from './engine/pdfRuntime/document/pdfDocumentAst.js';
import type { createPdfDocumentAst } from './engine/pdfRuntime/document/pdfDocumentAst.js';

type Ast = ReturnType<typeof createPdfDocumentAst>;
type Handle = {documentId:string;revision:number;nodeId:string};
type Entry = {nodeId:string;key:string};
type Row = Record<string,unknown>;
type Chunk = {items:Row[];nextOffset?:number | null;unreadable?:unknown[]};
function isChunk(value:unknown):value is Chunk {
  return isObject(value) && isList(value.items) && value.items.every(isObject)
    && (value.nextOffset == null || finite(value.nextOffset))
    && (value.unreadable === undefined || isList(value.unreadable));
}
export type ComparisonPage = {
  page:number; handle:Handle; text:string; words:string[]; textNodes:Entry[]; objects:Entry[];
  content:string; appearance:string; encoding:string; environment:string; size:string;
};
export type ComparisonPlan = {source:string;pages:ComparisonPage[]};
function entries(value: unknown): value is Entry[] {
  return isList(value) && value.every(row=>isObject(row) && typeof row.nodeId==='string' && typeof row.key==='string');
}

function isPage(value: unknown): value is ComparisonPage {
  if(!isObject(value) || !finite(value.page) || !isObject(value.handle))return false;
  const {documentId,revision,nodeId}=value.handle;
  return typeof documentId==='string' && finite(revision) && typeof nodeId==='string'
    && typeof value.text==='string' && strings(value.words) && entries(value.textNodes) && entries(value.objects)
    && typeof value.content==='string' && typeof value.appearance==='string' && typeof value.encoding==='string'
    && typeof value.environment==='string' && typeof value.size==='string';
}

export function comparisonPlan(value: unknown): ComparisonPlan {
  if(!isObject(value) || typeof value.source!=='string' || !isList(value.pages) || !value.pages.every(isPage))
    throw new TypeError('Invalid PDF comparison plan');
  return {source:value.source,pages:value.pages};
}

const hash=(value:unknown)=>createHash('sha256').update(JSON.stringify(value)).digest('hex');
const digest=(bytes:Uint8Array)=>createHash('sha256').update(bytes).digest('hex');
const nodeIdOf=(row:unknown)=>isObject(row) && typeof row.nodeId==='string'?row.nodeId:undefined;
const excluded = new Set(['source','editTarget','handle','nodeId','resourceId','occurrenceId','pageNumber','pageRef','id','ref','documentId','revision','paintIndex']);
const shape=(v:unknown)=>JSON.stringify(v,(key,value:unknown)=>excluded.has(key)?undefined:value);

export async function pdfComparisonPlan(ast:Ast, options:Parameters<typeof readPdfAgentAst>[2], signal:AbortSignal,
  only?:number):Promise<ComparisonPlan> {
  const pages:ComparisonPage[]=[];
  const source=ast.source.digest;
  const start=only===undefined?1:only;
  const end=only===undefined?ast.pages.length:Math.min(only,ast.pages.length);
  let remaining=250000;
  for(let page=start;page>0&&page<=end;page++){
    if((page-start)%4===3)await new Promise<void>(resolve=>setImmediate(resolve));
    signal.throwIfAborted();
    const entry=itemAt(ast.pages, page-1);
    const handle={documentId:ast.documentId,revision:ast.revision,nodeId:entry.meta.nodeId};
    const collect=(scope:'text'|'objects'|'annotations')=>{
      let offset=0;
      const rows:Row[]=[];
      while(true){
        const chunk=readPdfAgentAst(ast,{scope,page,offset,limit:100,...(scope==='text'?{order:'drawing',fontDiagnostics:true}:{})},
          {...options,signal});
        if(!isChunk(chunk))throw new Error('PDF 比对读取结果无效');
        if(chunk.unreadable?.length)throw new Error('无法完整比对第 '+page+' 页');
        remaining-=chunk.items.length;
        if(remaining<0)throw new Error('比对对象数超过限制，请改用手动选页比对。');
        rows.push(...chunk.items);
        if(chunk.nextOffset===undefined || chunk.nextOffset===null)break;
        if(chunk.nextOffset<=offset)throw new Error('PDF 比对读取未前进');
        offset=chunk.nextOffset;
      }
      return rows;
    };
    const runs=collect('text');
    const textNodes=runs.map(r=>({nodeId:nodeIdOf(r.astSelection)??handle.nodeId,key:hash(r.text)}));
    const text=hash(runs.map(r=>r.text));
    const words=Array.from(new Set(runs.flatMap(r=>String(r.text).normalize('NFC').match(/[\p{L}\p{N}]+/gu)??[]))).slice(0,128);
    const environment=hash(runs.map(r=>isObject(r.fontDiagnostics)?r.fontDiagnostics.sha256:undefined));
    const size=hash([entry.cropBox,entry.mediaBox,entry.rotation,entry.userUnit]);
    const layout=runs.map(r=>[r.transform,r.fontSize,r.fontName,r.renderingMode,r.paintsVisibleInk]);
    const objects=collect('objects').map(r=>{
      const item=r.item;
      if(!isObject(item))throw new Error('PDF 比对对象无效');
      const match=typeof item.resourceId==='string' && /^pdf-image:(\d+):(\d+):/u.exec(item.resourceId);
      const image=match && ast.model.objects.get(match[1]+' '+match[2])?.value;
      return {nodeId:nodeIdOf(item.source)??nodeIdOf(item.editTarget)??handle.nodeId,
        key:hash([r.type,shape(item),isPdfStream(image)?digest(image.data):undefined])};
    });
    for(const r of collect('annotations'))objects.push({nodeId:nodeIdOf(r.handle)??handle.nodeId,key:hash(shape(r.annotation))});
    const programs: (string | readonly PdfValue[])[][]=[];
    const streams: string[]=[];
    const raw=entry.dict.entries.Contents;
    const resolved=ast.model.resolve(raw);
    let depth=0;
    for(const ref of (isList(resolved)?resolved:[raw])){
      if(!ref)continue;
      const stream=ast.model.resolve(ref);
      if(isPdfStream(stream))streams.push(digest(stream.data));
      if(!isPdfRef(ref))continue;
      const decoded=readPdfAstContentStream(ast,ref,{compatibilityDepth:depth});
      if(!decoded)continue;
      depth=decoded.compatibilityDepth??0;
      for(const node of decoded.nodes){
        if(node.kind!=='operator'||node.category==='text-showing')continue;
        programs.push([node.operator,node.operands]);
      }
    }
    const appearance=hash([size,objects.map(o=>o.key),programs,layout]);
    pages.push({page,handle,text,words,textNodes,objects,content:hash([appearance,text]),appearance,
      encoding:hash(streams),environment,size});
  }
  return {source,pages};
}

function anchors(pairs:Array<[number,number]>) {
  // Only a reversal of relative order counts as movement. An insertion
  // or deletion shifts page numbers without disturbing this subsequence.
  const tails:number[]=[],prev:number[]=[];
  pairs.forEach(([,j],k)=>{
    let lo=0,hi=tails.length;
    while(lo<hi){
      const mid=(hi+lo)>>>1;
      if(itemAt(pairs,itemAt(tails, mid))[1]<j)lo=mid+1;else hi=mid;
    }
    prev[k]=lo?itemAt(tails, lo-1):-1;
    tails[lo]=k;
  });
  const fixed=new Set<number>();
  for(let k=tails.at(-1)??-1;k>=0;k=itemAt(prev, k))fixed.add(itemAt(pairs, k)[0]);
  return fixed;
}

export function alignPdfPages(a:ComparisonPlan,b:ComparisonPlan) {
  const left=a.pages,right=b.pages;
  const matches=new Map<number,number>(),used=new Set<number>();
  const pair=(i:number,j:number)=>{matches.set(i,j);used.add(j)};
  const buckets=new Map<string,{index:number,values:number[]}>();
  for(const [j,p] of right.entries()){
    const bucket=buckets.get(p.content)??{index:0,values:[]};
    bucket.values.push(j);buckets.set(p.content,bucket);
  }
  for(const [i,p] of left.entries()){
    const bucket=buckets.get(p.content);
    if(bucket&&bucket.index<bucket.values.length)pair(i,itemAt(bucket.values, bucket.index++));
  }
  // Anchor changed spans against exact neighbours before inspecting their
  // text, dimensions and drawing operations. Never match over a used page.
  const base=[...matches.entries()];
  const fixed=anchors(base);
  let l=-1,r=-1;
  const end:[number,number]=[left.length,right.length];
  for(const [endL,endR] of [...base.filter(([i])=>fixed.has(i)),end]){
    const candidates:number[]=[];
    for(let j=r+1;j<endR;j++)if(!used.has(j))candidates.push(j);
    let cursor=0;
    for(let i=l+1;i<endL;i++){
      if(matches.has(i)||cursor>=candidates.length)continue;
      const p=itemAt(left, i),terms=new Set(p.words);
      let best=cursor,score=0;
      for(let k=cursor;k<Math.min(cursor+24,candidates.length);k++){
        const q=itemAt(right,itemAt(candidates, k));
        const weight=Number(p.appearance===q.appearance)*4+Number(p.text===q.text&&terms.size>0)*4+
          Number(p.size===q.size)+2*q.words.filter(word=>terms.has(word)).length/Math.max(1,terms.size+q.words.length);
        if(weight>score){best=k;score=weight}
      }
      if(endL-i>candidates.length-cursor && score<=1)continue;
      pair(i,itemAt(candidates, best));cursor=best+1;
    }
    l=endL;r=endR;
  }
  const ordered=[...matches.entries()].sort((x,y)=>x[0]-y[0]);
  const stationary=anchors(ordered);
  const reverse=new Map(ordered.map(([i,j])=>[j,i]));
  const rows:Array<{left?:ComparisonPage;right?:ComparisonPage;moved:boolean}>=[];
  let next=0;
  for(const [j,page] of right.entries()){
    const i=reverse.get(j);
    if(i!==undefined&&stationary.has(i)){
      while(next<i){if(!matches.has(next))rows.push({...optionalField('left', left[next]),moved:false});next++}
    }
    rows.push({...optionalField('left', i===undefined?undefined:left[i]),right:page,moved:i!==undefined&&!stationary.has(i)});
  }
  for(;next<left.length;next++)if(!matches.has(next))rows.push({...optionalField('left', left[next]),moved:false});
  return rows;
}

type Pair=ReturnType<typeof alignPdfPages>[number];
export function comparePdfNodes({left,right,moved}:Pair,pixels?:number) {
  const changes:string[]=[];
  if(!left)changes.push('inserted');
  else if(!right)changes.push('deleted');
  else {
    if(moved)changes.push('moved');
    if(left.text!==right.text)changes.push('text');
    if(left.appearance!==right.appearance)changes.push('objects');
    if(left.content===right.content){
      if(left.encoding!==right.encoding)changes.push('reencoded');
      if(pixels&&left.environment!==right.environment)changes.push('render-environment');
      else if(pixels)changes.push('visual');
    }
  }
  const side=(p?:ComparisonPage)=>p?{page:p.page,handle:p.handle}:undefined;
  const diff=(key:'textNodes'|'objects')=>{
    const a=left?.[key]??[],b=right?.[key]??[];
    const list: { before: string | undefined; after: string | undefined; }[]=[];
    for(let i=0;i<Math.max(a.length,b.length);i++)if(a[i]?.key!==b[i]?.key)
      list.push({before:a[i]?.nodeId,after:b[i]?.nodeId});
    return list;
  };
  return {left:side(left),right:side(right),changes,pixelsChecked:pixels!==undefined,
    ...(pixels===undefined?{}:{textNodes:diff('textNodes'),objectNodes:diff('objects')})};
}
