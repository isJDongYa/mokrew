import { imageRegions,reviewCharacters,type imagePlacements } from './pdfOcrGeometry.js';
import { randomUUID } from 'node:crypto';
import type { OcrLine } from '@mokrew/document/canvas/image-recognition';
import type { createPdfDocumentAst } from './pdfDocumentAst.js';

type Tree=ReturnType<typeof createPdfDocumentAst>;
type Details={
  inputSha256:string; width:number; height:number; region:number[]; userToPage:number[];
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
    for(const nested of Object.values(value)) freeze(nested);
    Object.freeze(value);
  }
  return value;
}

export function attachOcrCandidates(tree:Tree,page:number,lines:OcrLine[],details:Details) {
  const pageId=tree.pages[page-1]?.meta.nodeId;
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

type InputRun=OcrLine & {lineId?:number;confirmed?:boolean};
type InputPage={pageNumber:number;region?:number[];candidateId?:string;runs:InputRun[]};

export function resolveOcrCandidates(base:Tree,staged:Tree,pages:InputPage[],channel:'agent'|'editor'='editor') {
  return pages.map(entry=>{
    if(entry.candidateId===undefined) return entry;
    const {pageNumber,region}=entry;
    const candidate=current(base).get(pageNumber);
    if(staged!==base || !candidate || candidate.candidateId!==entry.candidateId
        || candidate.pageId!==staged.pages[pageNumber-1]?.meta.nodeId
        || region && JSON.stringify(region)!==JSON.stringify(candidate.details.region))
      throw new Error('识别建议已失效，请重新识别原页');
    const used=new Set<number>();
    const runs=entry.runs.map(({lineId,...run})=>{
      const source=lineId!==undefined && Number.isSafeInteger(lineId) ? candidate.items[lineId] : undefined;
      if(!source || used.has(source.lineId) || source.confidence!==run.confidence
          || JSON.stringify(source.rect)!==JSON.stringify(run.rect)) throw new Error('识别建议与原始范围不一致');
      used.add(source.lineId);
      const corrected=source.text!==run.text;
      if (source.sensitive && !corrected && run.confirmed!==true)throw new Error('请单独核对识别建议中的金额或编号后再确认。');
      const {text,rect,confidence}=run;
      const colors=run as {background?:number[];color?:number[]};
      return {text,rect,confidence,corrected,...(colors.background?{background:colors.background,color:colors.color}:{}),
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
