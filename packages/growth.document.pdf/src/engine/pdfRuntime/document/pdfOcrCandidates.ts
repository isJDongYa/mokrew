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
import { isObject, isList } from '@mokrew/contracts/field-values';
import { pdfPageAt } from '@mokrew/document/pdf/document/pdfPageTree';
import { imageRegions,reviewCharacters,type imagePlacements } from './pdfOcrGeometry.js';
import { randomUUID } from 'node:crypto';
import type { OcrLine } from '@mokrew/document/canvas/image-recognition';
import type { createPdfDocumentAst } from './pdfDocumentAst.js';

type Tree=ReturnType<typeof createPdfDocumentAst>;
type Details={
  wholePage?:boolean;inputSha256:string; width:number; height:number; region:number[]; userToPage:number[];
  languages:string[]; rotation:number; engine:string; version:string;
  engineRevision:number;systemVersion:string;platform:string;images:ReturnType<typeof imagePlacements>;
  preprocess?:{turn:number;deskew:number;contrast:number;threshold:number;denoise:boolean;sourceChanged:boolean};
  pixelTransform?:{pageToSurface:number[];surfaceToPage:number[];userToSurface:number[];surfaceToUser:number[]};
};
type Candidate={
  page:number; pageId:string; documentId:string; revision:number; candidateId:string;
  details:Details; items:(OcrLine & {lineId:number;lowConfidence:boolean;review:ReturnType<typeof reviewCharacters>;sensitive:boolean})[];
  bytes:number; expires:number;
};

// Suggestions form a detached, immutable branch of this one live AST. They are
// never used in normal reading, page rendering, history or compilation.
const branches=new WeakMap<Tree,Map<number,Candidate>>();
const ceiling=16*1024*1024;
function current(tree:Tree) {
  const pages=branches.get(tree) ?? new Map<number,Candidate>();
  const now=performance.now();
  for(const [number,value] of pages) if(value.expires<=now) pages.delete(number);
  return pages;
}
function freeze<T>(value:T):T {
  if(value && typeof value==='object') {
    for(const key in value) if(Object.hasOwn(value,key)) freeze(value[key]);
    Object.freeze(value);
  }
  return value;
}

export function attachOcrCandidates(tree:Tree,page:number,lines:OcrLine[],details:Details) {
  const pageId=pdfPageAt(tree.pages,page)?.meta.nodeId;
  if(!pageId) throw new Error('找不到识别来源页');
  const candidateId=randomUUID();
  const items=lines.map((line,lineId)=>{
    const review=reviewCharacters(line);
    const digits=(text:string)=>JSON.stringify(text.match(/[+-]?\d+(?:[.,]\d+)*/gu));
    const sensitive=/\d{2,}|[$¥￥€£]\s*\d/u.test(line.text) && (line.confidence<.75 ||
      !!line.alternatives?.some(a=>digits(a.text)!==digits(line.text)));
    return {...line,lineId,lowConfidence:line.confidence<0.75,review,sensitive};
  });
  const bytes=Buffer.byteLength(JSON.stringify({items,details}));
  if(bytes>ceiling || items.length>1500) throw new Error('识别建议超出单页容量，请缩小选区');
  const pages=current(tree);
  pages.delete(page);
  let total=bytes;
  for(const row of pages.values()) total+=row.bytes;
  for(const [index,row] of pages) {
    if(pages.size<200 && total<=ceiling) break;
    pages.delete(index);
    total-=row.bytes;
  }
  pages.set(page,freeze(structuredClone({page,pageId,documentId:tree.documentId,revision:tree.revision,
    candidateId,details,items,bytes,expires:performance.now()+1800000})));
  branches.set(tree,pages);
  return {candidateId,runs:items.map(({text,rect,confidence,lineId,review,sensitive})=>({text,rect,confidence,lineId,
    ...(review.length?{review,sensitive}:{})}))};
}

// Candidate identities belong to one immutable AST revision. Replacing
// the branch invalidates all older cursors and write proposals, but keeps
// each surviving line's original id for recognition provenance.
export function dropOcrCandidate(tree:Tree,page:unknown,candidateId:unknown,lineId:unknown) {
  if (typeof page!=='number' || !Number.isSafeInteger(page) || page<1 || !pdfPageAt(tree.pages,page) ||
      !Number.isSafeInteger(lineId) || typeof candidateId!=='string')
    throw new Error('请选择当前页的识别候选。');
  const pages=current(tree);
  const before=pages.get(page);
  if (!before || before.candidateId!==candidateId || before.documentId!==tree.documentId ||
      before.revision!==tree.revision || before.pageId!==pdfPageAt(tree.pages,page).meta.nodeId)
    throw new Error('识别建议已变更，请重新查询该页。');
  const items=before.items.filter(row=>row.lineId!==lineId);
  if (items.length===before.items.length) throw new Error('未找到这条识别候选。');
  if (!items.length) {
    pages.delete(page);
    return {page,total:0};
  }
  const bytes=Buffer.byteLength(JSON.stringify({items,details:before.details}));
  const next=freeze({...before,items,bytes,candidateId:randomUUID()});
  pages.set(page,next);
  return {page,total:items.length,candidateId:next.candidateId};
}

export function readOcrCandidates(tree:Tree,page:number,candidateId:unknown,offset:number,limit:number) {
  const value=current(tree).get(page);
  if(candidateId!==undefined && candidateId!==value?.candidateId || offset>0 && !candidateId)
    throw new Error('识别建议已变更，请重新查询该页');
  if(!value) return {page,stage:'none',items:[],total:0};
  const {details,items,pageId}=value;
  return {stage:'unconfirmed',sourceType:'ocr-candidate',nativeEditable:false,compiled:false,page,pageId,candidateId:value.candidateId,details,
    items:items.slice(offset,offset+limit).map(line=>({...line,images:imageRegions(line.rect,details.images),
      ...(line.words?{words:line.words.map(word=>({...word,images:imageRegions(word.rect,details.images)}))}:{})})),total:items.length,
    ...(offset+limit<items.length?{nextOffset:offset+limit}:{})};
}

type InputPage=import('../editing/pdfOcrTextLayer.js').LayerRequest['pages'][number];

type BatchDecision={lineId:number;text:string;confirmed:true};
type BatchProposal={pageNumber:number;candidateId:string;decisions:BatchDecision[]};

export function batchProposals(value:unknown):value is BatchProposal[] {
  return isList(value) && value.every(row=>isObject(row) && typeof row.pageNumber==='number'
    && typeof row.candidateId==='string' && isList(row.decisions)
    && row.decisions.every(item=>isObject(item) && typeof item.lineId==='number' && typeof item.text==='string' && item.confirmed===true));
}

// The client only returns decisions on uncertain digits. All other text and
// geometry are taken from the immutable candidate attached to the source AST.
export function batchOcrPages(tree:Tree,proposals:BatchProposal[],languages:string[]):InputPage[] {
  const entries=current(tree);
  return proposals.map(({pageNumber,candidateId,decisions})=>{
    const candidate=entries.get(pageNumber);
    if(!candidate?.details.wholePage || candidate.candidateId!==candidateId || candidate.revision!==tree.revision
        || JSON.stringify(candidate.details.languages)!==JSON.stringify(languages) || !Array.isArray(decisions))
      throw new Error('识别建议已失效，请重新识别原页。');
    const rows=new Map(candidate.items.map(row=>[row.lineId,row]));
    const reviewed=new Map<number,string>();
    for(const decision of decisions) {
      const line=decision && rows.get(decision.lineId);
      if(!line?.sensitive || !Number.isSafeInteger(decision.lineId) || reviewed.has(line.lineId)
        || decision.confirmed!==true || typeof decision.text!=='string' || !decision.text.trim())
        throw new Error('请逐行确认识别中需要核对的数字。');
      reviewed.set(line.lineId,decision.text);
    }
    const runs=candidate.items.map(({text,lineId,rect,confidence,sensitive})=>{
      const corrected=reviewed.get(lineId);
      if(sensitive && !corrected)throw new Error('第 '+pageNumber+' 页仍有未经确认的数字。');
      return {text:corrected??text,lineId,rect,confidence,...(sensitive?{confirmed:true}:{})};
    });
    return {pageNumber,candidateId,runs};
  }).filter(page=>page.runs.length);
}

export function resolveOcrCandidates(base:Tree,staged:Tree,pages:InputPage[],channel:'agent'|'editor'='editor') {
  return pages.map(entry=>{
    if(entry.candidateId===undefined) return entry;
    const {pageNumber,region}=entry;
    const candidate=current(base).get(pageNumber);
    if(staged!==base || !candidate || candidate.candidateId!==entry.candidateId
        || candidate.pageId!==pdfPageAt(staged.pages,pageNumber)?.meta.nodeId
        || region && JSON.stringify(region)!==JSON.stringify(candidate.details.region))
      throw new Error('识别建议已失效，请重新识别原页');
    const rows=new Map(candidate.items.map(row=>[row.lineId,row]));
    const used=new Set<number>();
    const runs=entry.runs.map(({lineId,...run})=>{
      const source=lineId!==undefined && Number.isSafeInteger(lineId) ? rows.get(lineId) : undefined;
      if(!source || used.has(source.lineId) || source.confidence!==run.confidence
          || JSON.stringify(source.rect)!==JSON.stringify(run.rect)) throw new Error('识别建议与原始范围不一致');
      used.add(source.lineId);
      const corrected=source.text!==run.text;
      if (source.sensitive && !corrected && run.confirmed!==true)throw new Error('请单独核对识别建议中的金额或编号后再确认。');
      const {text,rect,confidence}=run;
      return {text,rect,confidence,corrected,...(run.background?{background:run.background,color:run.color,cover:run.cover}:{}),
        recognition:{channel,revision:candidate.details.engineRevision,pageRevision:candidate.revision,
          line:source.lineId,input:candidate.details.inputSha256,languages:candidate.details.languages.join(',')||'auto',
          reviewed:source.review.length,confirmed:run.confirmed===true||corrected}};
    });
    // Never persist the uncorrected text, competing candidates or screenshots.
    return {pageNumber,...(region?{region}:{}),runs};
  });
}

export function pdfOcrCandidateUsage(tree?:Tree) {
  const pages=tree?current(tree):new Map<number,Candidate>();
  return {entries:pages.size,bytes:[...pages.values()].reduce((total,item)=>total+item.bytes,0),
    maxEntries:200,maxBytes:ceiling};
}

export function clearOcrCandidates(tree:Tree) {
  branches.delete(tree);
}
export function captureOcrRollback(tree:Tree) {
  const value=branches.get(tree);
  return ()=>{if(value) branches.set(tree,value)};
}
