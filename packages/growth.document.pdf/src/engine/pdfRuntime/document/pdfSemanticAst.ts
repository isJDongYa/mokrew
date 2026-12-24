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
import { isPair } from '@mokrew/contracts/pdf-values';
import { omitUndefined, optionalField, object, itemAt, isObject, isList } from '@mokrew/contracts/field-values';
import { type PdfPageInterpretation } from '../pdfTypes.js';
import { pdfPageAt } from '@mokrew/document/pdf/document/pdfPageTree';
import type { PdfEnvironment, PdfFormFieldSnapshot, PdfImageResourceSnapshot, PdfPathHit, PdfFormHit } from '../pdfTypes.js';
import { unlabelledOutlines } from './pdfTextSource.js';
import {bindPdfAttachment,bindPdfFileAnnotation,type AttachmentBinding} from './pdfAttachmentResources.js';
import { inspectPdfClipImpact } from '../editing/pdfPageVectorEditing.js';
import { pdfEditHints } from './pdfEditHints.js';
import { outlineHeadings, paragraphRegions } from './pdfParagraphRegions.js';
import { tableCells,tableSequence } from './pdfTableAst.js';
import { createPdfRenderDocument } from '../pdfEngine.js';
import { pdfPageToUserTransform, pdfPageUserSpaceTransform, pdfPageViewportSize } from '../geometry/pdfPageGeometry.js';
import { pdfObjectPoint, type PdfObjectHitContext } from '../geometry/pdfObjectPoint.js';
import { createPdfOptionalContentVisibilityContext } from '../content/pdfOptionalContentVisibility.js';
import { interpretPdfPage } from '../content/pdfPageInterpreter.js';
import { orderPdfPageText } from './pdfReadingOrder.js';
import { composePdfPageText, searchPdfPageText } from './pdfPageSnapshot.js';
import type { createPdfDocumentAst } from './pdfDocumentAst.js';

type Ast = ReturnType<typeof createPdfDocumentAst>;
type Request = Record<string,unknown>;
type Options = {exportText?:'plain'|'structured';tableExport?:boolean;filePath?:string; environmentBonds?:PdfEnvironment; signal?:Pick<AbortSignal,'throwIfAborted'>; readOnly?:boolean;bindAttachment?:AttachmentBinding; hitContext?:PdfObjectHitContext};
type Run = {
  sourceType?:string;rect?:readonly number[];fontName?:string;fontSize?:number;layerSources?:import('../pdfTypes.js').PdfLayerSource[];
  ocrRecognition?:NonNullable<import('../pdfTypes.js').PdfTextShowingContext['ocr']>['ocrRecognition'];
  text:string; x:number; y:number; width:number; height:number; readingLine?:number;
  glyphs?:{start:number;end:number}[];
  compoundGlyphRanges?:[number,number][];
  glyphPositions?:Request[]; verticalGlyphs?:{start:number;end:number;points:number[]}[];
  source?:string; style?:Request; ocrBlock?:unknown; astSelection?:Request; contentSource?:Request; editTarget?:import('../pdfTypes.js').PdfTextEditTarget;
  nativeSources?:{selection?:Request;origin?:Request}[];
  shaped?:boolean;clusters?:Request[];split?:{basis:string;operand:Request;start:number;end:number};
  structureElementId?:string; readingColumn?:number; spaceBefore?:boolean; transform?:number[]; paintsVisibleInk?:boolean;
  readingBaseline?:number[];groupingConflict?:string;readingRegion?:string;
  layoutBreak?:import('./pdfReadingEvidence.js').TextLayoutBreak;
  language?:string; vectorAlternative?:{nodeId?:string;streamRef?:string;operatorIndex?:number;segments:number};
  nativeEditRestriction?:string; advances?:[string,number,number][]; sourceCodes?:import('../pdfTypes.js').PdfTextItemSnapshot['sourceCodes'];
};
type Element = import('../pdfTypes.js').PdfStructureElementSnapshot;

// Compare identities within the same immutable page. Paint order alone shifts
// as optional content is enabled. Separate repeated instances by transform.
function layerIdentity(type:string,record:unknown) {
  const item=object(record);
  const source=object(item.astSelection ?? item.source ?? item.contentSource ?? item.editTarget);
  const origin=object(item.contentSource);
  const calls=object(origin.formPath).calls;
  return JSON.stringify([type,source.nodeId,origin?.streamReference,isList(calls)?calls.map(edge=>object(edge).nodeId):undefined,source.operatorIndex,source.textOperandIndex,
    item.occurrenceId,item.transform,item.matrix,item.x,item.y,item.text,item.resourceId]);
}

// Password widget summaries may repeat a field's value in rich text,
// inheritable defaults, annotation contents or actions. Only expose layout
// and identity here, irrespective of which dictionary supplied the value.
function sensitiveField(field:PdfFormFieldSnapshot) {
  return field.type==='Tx' && Boolean(Number(field.flags)&8192);
}
function widgetSummary(widget:Request) {
  const {id,ref,pageNumber,pageRef,subtype,rect,flags}=widget;
  return {id,ref,pageNumber,pageRef,subtype,rect,flags,masked:true};
}
function fieldSummary(field:PdfFormFieldSnapshot) {
  if(!sensitiveField(field)) return field;
  const {id,ref,parentRef,childRefs,terminal,type,name,partialName,flags,maxLength}=field;
  return {id,ref,parentRef,childRefs,terminal,type,name,partialName,flags,maxLength,masked:true,
    ...(isList(field.widgets)?{widgets:field.widgets.map(widgetSummary)}:{})};
}

function integer(value:unknown, min:number,max:number) {
  if (typeof value !== 'number' || !Number.isSafeInteger(value) || value<min || value>max) {
    throw new RangeError('PDF 读取范围无效');
  }
  return value;
}

export function selectPdfPages(ast:Ast, labels: {label:string}[], request:Request) {
  const count = ast.pages.length;
  const pages = Array.from({length:count},(_,i)=>i+1);
  if (request.pageId !== undefined || request.label !== undefined) {
    if (request.page !== undefined || request.lastPage !== undefined ||
        (request.pageId !== undefined && request.label !== undefined)) throw new Error('请选择一种 PDF 页定位方式');
    const hits = pages.filter(page=>request.pageId !== undefined
      ? pdfPageAt(ast.pages,page).meta.nodeId===request.pageId : (labels[page-1]?.label ?? String(page))===request.label);
    if (!hits.length) throw new Error('未找到 PDF 页');
    return hits;
  }
  const reverse=(request.scope==='paragraphs'||request.scope==='tables') && request.nodeId!==undefined;
  if(reverse && (typeof request.nodeId!=='string' || !request.nodeId || request.nodeId.length>512)) throw new Error('PDF 片段定位无效');
  const start = integer(request.page ?? 1,1,count);
  const end = integer(request.lastPage ?? (request.page===undefined &&
    (reverse||request.scope==='search'||request.scope==='annotations'||request.scope==='objects') ? count : start),start,count);
  return pages.slice(start-1,end);
}

function pattern(request:Request) {
  if (request.scope!=='search') return;
  if(typeof request.query!=='string'||!request.query.trim()||request.query.length>2000) throw new Error('PDF 搜索词无效');
  const literal = normalized(request.query.trim(), request.normalize).text.split(/\s+/u).map(part=>part.replace(/[.*+?^$(){}|[\]\\]/gu,'\\$&')).join('\\s+');
  const boundary = '[\\p{L}\\p{M}\\p{N}_]';
  return new RegExp(request.wholeWord ? '(?<!'+boundary+')'+literal+'(?!'+boundary+')' : literal,
    request.caseSensitive ? 'gu' : 'giu');
}

const graphemes=new Intl.Segmenter('und',{granularity:'grapheme'});

function normalized(value:string,form:unknown) {
  if (form===undefined || form==='none') return {text:value,start:(i:number)=>i,end:(i:number)=>i};
  if (form!=='NFC' && form!=='NFKC') throw new Error('PDF 搜索规范化方式无效');
  let text='';
  const starts:number[]=[],ends:number[]=[];
  for (const {index,segment} of graphemes.segment(value)) {
    const part=segment.normalize(form);
    for (let i=0;i<part.length;i++) {
      starts.push(index);
      ends.push(index+segment.length);
    }
    text+=part;
  }
  return {text,start:(i:number)=>starts[i] ?? value.length,end:(i:number)=>ends[i-1] ?? 0};
}

type PageObject =
  | { type: 'image'; item: PdfImageResourceSnapshot }
  | { type: 'path'; item: PdfPathHit }
  | { type: 'form'; item: PdfFormHit };

function* pageObjects(page: {images: PdfImageResourceSnapshot[]; pathHits?: PdfPathHit[]; formHits?: PdfFormHit[]}): Generator<PageObject, void, void> {
  for (const item of page.images) yield {type:'image',item};
  for (const item of page.pathHits ?? []) yield {type:'path',item};
  for (const item of page.formHits ?? []) yield {type:'form',item};
}

function paintOrder(object:PageObject) {
  return (object.type==='image' ? object.item.paintOrder : object.item.source.paintOrder) ?? 0;
}

function validRect(rect:unknown): rect is [number, number, number, number] {
  if (!isList(rect) || rect.length!==4) return false;
  const [x1,y1,x2,y2]: readonly unknown[]=rect;
  return typeof x1==='number' && typeof y1==='number' && typeof x2==='number' && typeof y2==='number'
    && [x1,y1,x2,y2].every(Number.isFinite) && x1<x2 && y1<y2;
}

function transformedRect(rect:unknown, matrix:number[]) {
  if (!validRect(rect)) throw new Error('PDF 查询区域无效');
  const xs:number[]=[],ys:number[]=[];
  for (const x of [rect[0],rect[2]]) for (const y of [rect[1],rect[3]]) {
    xs.push(itemAt(matrix,0)*x+itemAt(matrix,2)*y+itemAt(matrix,4));
    ys.push(itemAt(matrix,1)*x+itemAt(matrix,3)*y+itemAt(matrix,5));
  }
  return [Math.min(...xs),Math.min(...ys),Math.max(...xs),Math.max(...ys)];
}

function bounds(run:Run) {
  if (run.verticalGlyphs?.length) {
    let l=Infinity,b=Infinity,r=-Infinity,t=-Infinity;
    for(const {points} of run.verticalGlyphs) for(let i=0;i+1<points.length;i+=2) {
      l=Math.min(l,itemAt(points,i)); r=Math.max(r,itemAt(points,i));
      b=Math.min(b,itemAt(points,i+1)); t=Math.max(t,itemAt(points,i+1));
    }
    if(l<r && b<t)return [l,b,r,t] as const;
  }
  const [a=1,b=0,c=0,d=1]=run.transform ?? [];
  const sx=Math.hypot(a,b)||1,sy=Math.hypot(c,d)||1;
  const dx=run.width*a/sx,dy=run.width*b/sx,hx=run.height*c/sy,hy=run.height*d/sy;
  return [run.x+Math.min(0,dx,hx,dx+hx),run.y+Math.min(0,dy,hy,dy+hy),
    run.x+Math.max(0,dx,hx,dx+hx),run.y+Math.max(0,dy,hy,dy+hy)] as const;
}

function textSource(run:Run) {
  if(run.vectorAlternative) return run.vectorAlternative.segments>=5?'outline':'vector-label';
  return run.source==='ocr' ? run.ocrBlock?'ocr-editable':'ocr-hidden' :
    run.paintsVisibleInk===false ? 'invisible' : 'native';
}

function clusterOffsets(text:string,glyphs?:readonly {start:number}[]) {
  const boundaries=glyphs && new Set(glyphs.map(g=>g.start));
  return [...Array.from(graphemes.segment(text),c=>c.index)
    .filter(i=>!boundaries || boundaries.has(i)),text.length];
}

function describeRun(run:Run, readOnly:boolean, details=false) {
  const {editTarget,glyphPositions,clusters:shapeClusters,...rest}=run;
  if(run.shaped && editTarget?.nodeId && shapeClusters) {
    return {...rest,sourceType:textSource(run),rect:bounds(run),...(details?{clusters:shapeClusters}:{}),
      ...(readOnly ? {readOnly:true,reason:'read-only',actions:[]} :
        {editTarget,actions:['replaceTextWithFont'],legalOffsets:[0,run.text.length]})};
  }
  const reason=readOnly ? 'read-only' : run.vectorAlternative ? textSource(run) : run.nativeEditRestriction ?? (run.source==='ocr' ? 'ocr'
    : run.paintsVisibleInk===false ? 'invisible' : !editTarget?.nodeId ? 'derived' : undefined);
  let utf16=0,byteOffset=0;
  const glyphs=run.advances?.map(([text,advance],index)=>{
    const code=run.sourceCodes?.[index];
    const start=utf16,byteStart=byteOffset;
    utf16+=text.length;
    byteOffset+=(code?.hex?.length ?? 0)/2;
    return {start,end:utf16,advance,...(details?glyphPositions?.[index]:{}),...(code?.hex ? {byteStart,byteEnd:byteOffset} : {})};
  });
  const direct=glyphs && run.advances?.map(g=>g[0]).join('')===run.text;
  const legalOffsets=direct ? clusterOffsets(run.text,glyphs) : [];
  const clusters: { start:number; end:number; text:string; glyphStart:number; glyphEnd:number; byteStart?:number; byteEnd?:number }[]=[];
  if(details && direct && glyphs) {
    let first=0;
    for (const end of legalOffsets.slice(1)) {
      let last=first;
      while(last<glyphs.length && itemAt(glyphs,last).start<end) last++;
      if(last<=first) continue;
      const start=itemAt(glyphs, first).start;
      clusters.push(omitUndefined({start,end,text:run.text.slice(start,end),glyphStart:first,glyphEnd:last,
        byteStart:itemAt(glyphs, first).byteStart,byteEnd:itemAt(glyphs, last-1).byteEnd}));
      first=last;
    }
  }
  return {...rest,sourceType:textSource(run), ...(direct?{glyphs}:{}),...(details&&direct?{clusters}:{}),
    rect:bounds(run), ...(reason || !direct
    ? {readOnly:true,reason:reason ?? 'substituted-text',actions:[]}
    : {...(editTarget !== undefined && { editTarget }),actions:['replaceText'],legalOffsets})};
}

function overlaps(rect:unknown, box:readonly number[]|undefined) {
  if (!validRect(rect)) return true;
  if (!box) return false;
  return itemAt(box, 0)<rect[2] && itemAt(box, 2)>rect[0] && itemAt(box, 1)<rect[3] && itemAt(box, 3)>rect[1];
}

function annotationBounds(box:unknown,matrix:number[]) {
  if(!validRect(box))return;
  return transformedRect(box,matrix);
}

function pagePoint(request:Request,matrix:number[]):[number,number] {
  if (!isPair(request.point)) throw new Error('PDF 查询点无效');
  const [u,v]=request.point;
  return request.space==='user' ? [itemAt(matrix,0)*u+itemAt(matrix,2)*v+itemAt(matrix,4),itemAt(matrix,1)*u+itemAt(matrix,3)*v+itemAt(matrix,5)] : [u,v];
}

// Recognition is independent of tool choice. Return only identities and
// geometry, with no field values or executable actions from the document.
function pointCandidates(request:Request,page:Parameters<typeof pdfPageViewportSize>[0],runs:Run[],annotations:Request[],fields:PdfFormFieldSnapshot[],
  hidden:ReadonlySet<unknown>,matrix:number[],readOnly:boolean) {
  const [x,y]=pagePoint(request,matrix);
  const intent=request.intent;
  if(intent!==undefined && !['read','text','annotate','fill','design'].includes(String(intent)))throw new Error('无效的 PDF 点选意图');
  const size=pdfPageViewportSize(page);
  const onPaper=x>=0 && y>=0 && x<=size.width && y<=size.height;
  const inside=(rect:readonly number[])=>x>=itemAt(rect, 0) && y>=itemAt(rect, 1) && x<=itemAt(rect, 2) && y<=itemAt(rect, 3);
  const candidates:{kind:string;id:string;layer:string;order:number;rect:readonly number[];visible:boolean;intents:string[];subtype?:string}[]=[];
  const widgets=new Map<string,PdfFormFieldSnapshot>();
  for(const f of fields) if(isList(f.widgets)) for(const w of f.widgets)widgets.set(w.ref??w.id,f);
  for(const [order,item] of annotations.entries()){
    const rect=annotationBounds(item.rect,matrix);
    if(!rect || !inside(rect))continue;
    const flags=Number(item.flags??0);
    const visible=onPaper && !(flags&(2|32)) && !hidden.has(String(item.id)) && item.screenVisible!==false;
    const field=widgets.get(String(item.ref??item.id));
    const kind=item.subtype==='Widget'?'field':item.subtype==='Link'?'link':'annotation';
    const intents:string[]=[];
    if(visible) {
      if(kind==='link')intents.push('read');
      if(!readOnly && kind==='field' && field && !sensitiveField(field)) {
        if(!(Number(field.flags)&1) && !(flags&64) && ['Tx','Ch','Btn'].includes(String(field.type)))intents.push('fill');
        if(!(flags&(64|128)))intents.push('design');
      }
      if(kind==='annotation')intents.push('annotate');
    }
    candidates.push({kind,id:String(item.id),layer:'annotation',order,rect,visible,intents,subtype:String(item.subtype)});
  }
  candidates.reverse();
  for(let order=runs.length-1;order>=0;order--){
    const run=itemAt(runs, order);
    // An appearance is represented by its owning annotation, never a second
    // independently editable body-text candidate.
    if(!run.contentSource?.streamReference || !run.astSelection?.nodeId)continue;
    const rect=bounds(run);
    if(!inside(rect))continue;
    const visible=onPaper && run.paintsVisibleInk!==false;
    candidates.push({kind:'text',id:String(run.astSelection.nodeId),layer:'content',order,rect,visible,
      intents:visible && !readOnly && run.editTarget?['text']:[]});
  }
  const selected=intent===undefined ? undefined : candidates.find(r=>r.visible && r.intents.includes(String(intent)))?.id;
  return {point:[x,y],space:'page',candidates,...(intent!==undefined?{intent,selected:selected??null}:{})};
}

function objectBounds(item:{transform?:number[]; matrix?:number[]; points?:number[]; stroke?:{width:number}}) {
  if (item.transform) return transformedRect([0,0,1,1],item.transform);
  if (!item.points || !item.matrix) return;
  const [a=1,b=0,c=0,d=1,e=0,f=0]=item.matrix;
  let left=Infinity,right=-Infinity,bottom=Infinity,top=-Infinity;
  for (let i=0;i<item.points.length;) {
    const op=item.points[i++];
    const n=op===2 ? 3 : op===3 ? 0 : 1;
    for (let j=0;j<n;j++) {
      const x=itemAt(item.points, i++),y=itemAt(item.points, i++),u=x*a+y*c+e,v=x*b+y*d+f;
      left=Math.min(left,u);right=Math.max(right,u);
      bottom=Math.min(bottom,v);top=Math.max(top,v);
    }
  }
  if (![left,right,bottom,top].every(Number.isFinite)) return;
  const pad=item.stroke?.width===0 ? .5 : (item.stroke?.width??0)*Math.max(Math.hypot(a,b),Math.hypot(c,d))/2;
  return [left-pad,bottom-pad,right+pad,top+pad];
}

function within(rect:unknown) {
  if (rect===undefined) return ()=>true;
  if (!validRect(rect)) {
    throw new Error('PDF 查询区域无效');
  }
  return (run:Run) => overlaps(rect,bounds(run));
}

function anchor(run:Run, start=0,end=run.text.length) {
  return {source:run.source ?? 'native', style:run.style, text:run.text.slice(start,end), start,end,
    bounds:[run.x,run.y,run.width,run.height],rect:bounds(run), ...optionalField('selection', run.astSelection), origin:run.contentSource,
    ...(run.split ? {split:run.split,start:run.split.start+start,end:run.split.start+end}:{}),
    ...(run.groupingConflict ? {groupingConflict:run.groupingConflict}:{}),
    ...(run.readingRegion ? {region:run.readingRegion}:{}),
    ...(run.nativeSources ? {nativeSources:run.nativeSources} : {}),
    ...(run.editTarget ? {editTarget:run.editTarget} : {readOnly:true,...(run.nativeEditRestriction?{reason:run.nativeEditRestriction}:{})})};
}

// Keep the exact UTF-16 match distinct from the smallest reference that can
// be copied without splitting a grapheme or one glyph's ToUnicode mapping.
function searchPart(run:Run,start:number,end:number) {
  const part=anchor(run,start,end);
  const matchStart=start,matchEnd=end;
  if (start!==0 || end!==run.text.length) {
    const offsets=clusterOffsets(run.text,run.glyphs)
      .filter(offset=>!run.compoundGlyphRanges?.some(([a,b])=>offset>a && offset<b));
    start=offsets.findLast(offset=>offset<=matchStart)??0;
    end=offsets.find(offset=>offset>=matchEnd)??run.text.length;
  }
  const selected=part.selection ? {...part,selection:{...part.selection,
    start:part.start+(start-matchStart),end:part.end+(end-matchEnd)},
    ...(start!==matchStart || end!==matchEnd ? {selectionAdjusted:true,selectionText:run.text.slice(start,end)}:{})} : part;
  if (start===0 && end===run.text.length) return selected;
  if (run.verticalGlyphs?.length) {
    const glyphs=run.verticalGlyphs.filter(glyph=>glyph.end>start && glyph.start<end);
    if (glyphs.length) {
      const rect=bounds({...run,verticalGlyphs:glyphs});
      return {...selected,rect,bounds:[rect[0],rect[1],rect[2]-rect[0],rect[3]-rect[1]]};
    }
    return {...selected,geometry:'whole-run'};
  }
  const glyphs=run.advances;
  if (!glyphs?.length || glyphs.map(g=>g[0]).join('')!==run.text) return {...selected,geometry:'whole-run'};
  let offset=0,total=0,left=Infinity,right=-Infinity;
  for (const [text,step] of glyphs) {
    const next=total+step;
    if (offset<end && offset+text.length>start) {
      left=Math.min(left,total,next);
      right=Math.max(right,total,next);
    }
    total=next;
    offset+=text.length;
  }
  const [a=1,b=0]=run.transform??[];
  const along=Math.hypot(a,b);
  if (!(along>0 && total>0 && Number.isFinite(total) && left<right)) return {...selected,geometry:'whole-run'};
  const scale=run.width/total;
  const x=run.x+a*left*scale/along,y=run.y+b*left*scale/along,width=(right-left)*scale;
  return {...selected,bounds:[x,y,width,run.height],rect:bounds({...run,x,y,width})};
}

const noWordGap=/[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Thai}]/u;
const startsList=/^\s*(?:[•◦‣●]|(?:\d{1,4}|[A-Za-z])[.)、]\s)/u;

function paragraphParameters(members:Run[]) {
  const authored=members[0]?.layoutBreak;
  if(authored?.params && members.every(r=>r.layoutBreak?.group===authored.group))return authored.params;
  const lines:{left:number;right:number;y:number}[]=[];
  for(const r of members) {
    const prev=lines.at(-1);
    if(prev && Math.abs(prev.y-r.y)<=Math.max(.1,r.height*.23)) {
      prev.left=Math.min(prev.left,r.x);
      prev.right=Math.max(prev.right,r.x+r.width);
    } else lines.push({left:r.x,right:r.x+r.width,y:r.y});
  }
  const left=Math.min(...lines.map(l=>l.left)),right=Math.max(...lines.map(l=>l.right));
  const lead=lines.slice(1).map((l,i)=>Math.abs(l.y-itemAt(lines, i).y)).sort((a,b)=>a-b);
  const tail=lines.slice(1);
  const aligned=(key:(l:typeof lines[number])=>number)=>lines.length>1 && lines.every(l=>Math.abs(key(l)-key(itemAt(lines, 0)))<.7);
  const indent=tail.length?itemAt(lines, 0).left-left:undefined;
  const hanging=tail.length?Math.max(0,Math.min(...tail.map(l=>l.left))-left):undefined;
  const align=aligned(l=>l.left)&&lines.length>2&&lines.slice(0,-1).every(l=>Math.abs(right-l.right)<.7)?'justify':
    aligned(l=>l.left)?'left':aligned(l=>l.right)?'right':aligned(l=>l.left+l.right)?'center':undefined;
  return [{source:'inferred',width:right-left,extent:'painted',lineHeight:lead[Math.floor(lead.length/2)],
    indent,hanging,align,lines:lines.length}];
}

function paragraphFlow(members:Run[]) {
  let text='';
  const boundaries:{offset:number;kind:string;length:number;source:string}[]=[];
  const parts=members.map((run,index)=>{
    const prior=members[index-1];
    const authored=run.layoutBreak;
    if (authored && (authored.index===0 || prior?.layoutBreak?.group===authored.group && prior.layoutBreak.index+1===authored.index)) {
      const gap=authored.before;
      if (gap || prior && prior.readingLine!==run.readingLine) {
        const breaks=gap.split('\n').length-1;
        boundaries.push({offset:text.length,kind:breaks>1?'paragraph-gap':breaks?'forced':gap?'word-gap':'wrap',
          length:gap.length,source:'layout'});
        text+=gap;
      }
    } else if (prior) {
      const size=Math.max(1,Math.min(prior.height,run.height));
      const newline=Math.abs((run.readingBaseline?.[1]??run.y)-(prior.readingBaseline?.[1]??prior.y))>size*.56;
      const gap=run.x-prior.x-prior.width;
      const adjacent=!/\s$/u.test(text) && !/^\s/u.test(run.text);
      const spacing=adjacent && (run.spaceBefore || (newline || gap>size*.18)
        && !noWordGap.test([...prior.text].at(-1)??'') && !noWordGap.test([...run.text][0]??'')
        && !/^[,.;:!?，。；：！？、）]/u.test(run.text) && !/[-‐‑]$/u.test(prior.text));
      if (newline || spacing) boundaries.push({offset:text.length,kind:newline?'wrap':'word-gap',
        length:spacing?1:0,source:'inferred'});
      if (spacing) text+=' ';
    }
    const groupStart=text.length;
    for (const match of run.text.matchAll(/\r\n?|\n|\u2028|\u2029/gu)) {
      boundaries.push({offset:groupStart+match.index,kind:'explicit',length:match[0].length,source:'native'});
    }
    text+=run.text;
    return {...anchor(run),groupStart,groupEnd:text.length};
  });
  const trailing=members.at(-1)?.layoutBreak?.after;
  if(trailing) {
    boundaries.push({offset:text.length,kind:trailing.includes('\n\n')?'paragraph-gap':trailing.includes('\n')?'forced':'word-gap',
      length:trailing.length,source:'layout'});
    text+=trailing;
  }
  return {text,parts,boundaries};
}

function continuesParagraph(previous:Run,run:Run,first:Run) {
  if (previous.layoutBreak || run.layoutBreak)
    return !!previous.layoutBreak && previous.layoutBreak.group===run.layoutBreak?.group && previous.layoutBreak.index+1===run.layoutBreak.index;
  if (previous.groupingConflict || run.groupingConflict) return false;
  if (startsList.test(run.text) || previous.readingColumn!==run.readingColumn) return false;
  const size=Math.max(previous.height,run.height);
  const drop=previous.y-run.y;
  return size>0 && drop>size*.55 && drop<=size*1.8 && Math.abs(run.x-first.x)<=size*1.1
    && Math.abs(previous.height-run.height)<=size*.24
    && Math.abs(previous.transform?.[1]??0)<.001 && Math.abs(run.transform?.[1]??0)<.001
    && !/[.?!。？！:：]\s*$/u.test(previous.text) && /\p{L}/u.test(previous.text);
}

// Grouping is a read-only derivation. Every member keeps its own source.
function groups(runs:Run[], elements:Element[], tables:boolean, linesOnly=false) {
  const byId = new Map(elements.map(e=>[e.id,e]));
  const blocks = new Map<string,{role:string; evidence:string; members:Run[]; row?:string;table?:string}>();
  let previous:Run|undefined;
  let line = 0;
  let previousKey:string|undefined;
  const splitLines=new Set<number|undefined>();
  for (let i=1;i<runs.length;i++) {
    const a=itemAt(runs, i-1),b=itemAt(runs, i);
    if (a.readingLine===b.readingLine && b.x-a.x-a.width>Math.max(b.height,a.height)*1.5) splitLines.add(b.readingLine);
  }
  for (const run of runs) {
    let parent = linesOnly ? undefined : byId.get(run.structureElementId ?? '');
    let block: { id: string; role: string; } | undefined,table: string | undefined,row: string | undefined;
    for(let depth=0;parent && depth<80;depth++) {
      const role=parent.effectiveRole?.role ?? parent.type ?? '';
      if (role==='Table') table??=parent.id;
      if (role==='TR') row??=parent.id;
      if (!block && (tables ? /^(TD|TH)$/u : /^(P|Title|H[1-6]?|LI|LBody|TD|TH|Caption|Note)$/u).test(role)) {
        block={id:parent.id,role};
      }
      parent=byId.get(parent.treeParentId ?? '');
    }
    if(tables && (!block||!table)) continue;
    const prior=previousKey && blocks.get(previousKey);
    const canFlow=!linesOnly && prior && prior.evidence==='geometry' && previous && !splitLines.has(run.readingLine)
      && !splitLines.has(previous.readingLine) && continuesParagraph(previous,run,itemAt(prior.members, 0));
    if(!previous || !prior || prior.evidence==='structure' || !canFlow && (run.groupingConflict || previous.groupingConflict || run.readingLine!==previous.readingLine
      || run.x-previous.x-previous.width > Math.max(run.height,previous.height)*1.5)) line++;
    const key = block?.id ?? 'line-'+line;
    previousKey=key;
    const existing=blocks.get(key);
    if(existing) existing.members.push(run);
    else blocks.set(key,{role:block?.role ?? 'line',evidence:block?'structure':'geometry',members:[run],...(row !== undefined && { row }),...(table !== undefined && { table })});
    previous=run;
  }
  return Array.from(blocks,([id,{role,evidence,members,row,table}])=>({
    id,role,evidence,row,table,column:members[0]?.readingColumn,readOnly:true,
    confidence:evidence==='structure'?'authored':members.some(r=>r.groupingConflict)||splitLines.has(members[0]?.readingLine)?'low':'inferred',
    ...(role==='LI'||role==='LBody'||startsList.test(members[0]?.text??'') ? {listItem:true}:{}),
    ...(role.match(/^H[1-6]$/u)?{headingLevel:Number(role[1])}:{}),
    ...(!tables ? {paragraphs:paragraphParameters(members)}:{}),
    ...paragraphFlow(members),
  }));
}

export function readPdfSemanticAst(ast:Ast, request:Request, options:Options) {
  const {scope} = request;
  if(request.order!==undefined && !['reading','geometry','drawing'].includes(String(request.order)))throw new Error('PDF 文字顺序无效');
  const sources=scope==='text-sources';
  const textQuery=sources || scope==='text';
  const sourceTypes=['native','invisible','ocr-editable','ocr-hidden','outline','vector-label'];
  if(sources)sourceTypes.push('image','outline-candidate');
  if(request.sourceType!==undefined && (!textQuery || !sourceTypes.includes(String(request.sourceType))))
    throw new Error('请选择有效的 PDF 文字来源');
  if (request.grouping!==undefined && (scope!=='paragraphs' || !['lines','flow'].includes(String(request.grouping)))) {
    throw new Error('PDF 段落分析方式无效');
  }
  if (request.regions!==undefined && (scope!=='paragraphs' || !['all','body'].includes(String(request.regions)))) {
    throw new Error('仅段落查询支持 PDF 跨页区域识别');
  }
  const offset = integer(request.offset ?? 0,0,Number.MAX_SAFE_INTEGER);
  const limit = options.tableExport && scope==='tables'?50000:integer(request.limit ?? 40,1,100);
  const match = pattern(request);
  const tableRow=request.tableRow===undefined ? undefined:integer(request.tableRow,1,500);
  const tableColumn=request.tableColumn===undefined ? undefined:integer(request.tableColumn,1,128);
  if (scope!=='tables' && (tableRow || tableColumn || request.tableId!==undefined)) throw new Error('行列选择仅用于 PDF 表格');
  const sequence=tableSequence();
  const tableWarnings:{page:number;code:string;id:string}[]=[];
  const fragments:{page:number;reason:string;readOnly:true;text:string;rect:readonly number[];selection?:Request;truncated:boolean}[]=[];
  let moreFragments=false;
  if (request.space!==undefined && request.space!=='page' && request.space!=='user') throw new Error('PDF 坐标系无效');
  if (request.fontDiagnostics!==undefined && (!textQuery || typeof request.fontDiagnostics!=='boolean'))
    throw new Error('仅 PDF 文字查询支持字体诊断');
  if (request.glyphDetails!==undefined && (!textQuery || typeof request.glyphDetails!=='boolean'))
    throw new Error('仅 PDF 文字查询支持字形明细');
  const doc = {...createPdfRenderDocument(ast,!options.readOnly),agentReading:true,...optionalField('querySignal', options.signal),fontDiagnostics:request.fontDiagnostics===true,
    glyphDetails:request.glyphDetails===true || scope==='tables',
    inspectGlyphs:request.glyphDetails===true,
    inspectLayerGeometry:request.layerVisibility!==undefined || request.layerMode!==undefined,inspectObjectPaths:scope==='objects'};
  const structure = doc.structure;
  const languages = new Map<string,string | undefined>((structure.logicalStructure?.elements??[]).map((item)=>[item.id,item.effectiveLanguage]));
  let layers:{usage:'View';mode:'all'|'visible';visibility:Record<string,boolean>}|undefined;
  let layerGroups:unknown[]|undefined;
  if(scope==='layers' || doc.inspectLayerGeometry) {
    const known=structure.optionalContent;
    const config=known?.defaultConfig;
    const locked=new Set<string>(config?.locked??[]);
    const base=createPdfOptionalContentVisibilityContext(doc,{usage:'View'}).groupVisibility();
    const radio:string[][]=config?.radioButtonGroups ?? [];
    if (scope==='layers') {
      const printable=createPdfOptionalContentVisibilityContext(doc,{usage:'Print'}).groupVisibility();
      layerGroups=(known?.groups??[]).map((group:{id:string})=>({...group,locked:locked.has(group.id),
        visible:base[group.id],printable:printable[group.id],exclusiveWith:radio.filter(r=>r.includes(group.id)).flat().filter(id=>id!==group.id)}));
    } else {
      const values=request.layerVisibility===undefined ? {} : request.layerVisibility;
      if (!isObject(values) || request.layerVisibility!==undefined && !Object.keys(values).length || Object.keys(values).length>128)
        throw new Error('PDF 图层选择无效');
      const visibility:Record<string,boolean>={};
      for (const [key,value] of Object.entries(values)) {
        if (!Object.hasOwn(base,key) || typeof value!=='boolean' || locked.has(key) && base[key]!==value)
          throw new Error('PDF 图层不存在或已锁定');
        visibility[key]=value;
      }
      for (const group of radio) if (group.some(id=>Object.hasOwn(visibility,id)) &&
        group.filter(id=>visibility[id]??base[id]).length>1) throw new Error('互斥 PDF 图层无法同时显示');
      layers={usage:'View',mode:request.layerMode==='all'?'all':'visible',visibility};
    }
  }
  const pages = selectPdfPages(ast,structure.pageLabels ?? [],request);
  const byPoint=scope==='objects' && request.point!==undefined;
  if(byPoint && (pages.length!==1 || request.page===undefined && request.pageId===undefined && request.label===undefined ||
    request.lastPage!==undefined || request.rect!==undefined)) throw new Error('请为 PDF 对象点选指定单页和点坐标');
  if(byPoint && !options.hitContext)throw new Error('PDF 对象点选需要图形环境');
  const unreadable: number[] = [];
  const errors:{page:number;reason:string}[]=[];
  const coverage:unknown[]=[];
  const contentDiagnostics:unknown[]=[];
  const emptyPages:number[]=[];
  const visited:number[]=[];
  if (request.editHints!==undefined && (typeof request.editHints!=='boolean' ||
    !['text','text-sources','objects','annotations','fields'].includes(String(scope)))) throw new Error('当前 PDF 查询范围不能返回编辑目标');
  const hints=request.editHints || scope==='fields'
    ? pdfEditHints(ast,String(scope),!!options.readOnly,structure.formFields??[]) : undefined;
  const items:unknown[] = [];
  let seen = 0, more=false;
  function push(item:unknown) {
    options.signal?.throwIfAborted();
    if (seen++ < offset) return true;
    if (items.length>=limit) { more=true; return false; }
    const editing=hints?.(object(item));
    items.push(editing ? {...object(item),...(request.editHints?{editing}:{}),
      ...(scope==='fields'?{writable:editing.actions.length>0,
        ...(editing.reason?{writeRestriction:editing.reason}:{})}:{})} : item);
    return true;
  }
  const handle=(ref:unknown)=>{
    const match=typeof ref==='string'?/^(\d+):(\d+)$/u.exec(ref):undefined;
    if (!match) return undefined;
    return {documentId:ast.documentId,revision:ast.revision,nodeId:'pdf:object:'+match[1]+':'+match[2]};
  };
  function bookmark(item:Request):Request {
    options.signal?.throwIfAborted();
    const target=typeof item.pageNumber==='number' ? ast.pages[item.pageNumber-1] : undefined;
    const pageId=target?.pageRef && item.pageRef===target.pageRef.objectNumber+':'+target.pageRef.generationNumber
      ? target.meta.nodeId : undefined;
    return {...item,handle:handle(item.ref),
      ...(pageId?{pageId,pageHandle:{documentId:ast.documentId,revision:ast.revision,nodeId:pageId}}:{}),
      ...(isList(item.items)?{items:item.items.filter(isObject).map(bookmark)}:{})};
  }
  const fixed = scope==='diagnostics' ? ast.diagnostics : scope==='outline' ? structure.outline : layerGroups;
  if (scope==='fields') {
    for (const field of structure.formFields ?? []) {
      if (!push({...fieldSummary(field),handle:handle(field.ref)})) break;
    }
  } else if (scope==='attachments') {
    for (const entry of structure.attachments) {
      if (!push(options.bindAttachment ? bindPdfAttachment(entry,options.bindAttachment) : entry)) break;
    }
  } else if (fixed) {
    for(const entry of fixed) {
      if(scope==='outline') {
        if(!push(bookmark(object(entry)))) break;
      } else if(!push(entry)) break;
    }
  } else {
    if (!['text','text-sources','search','objects','annotations','paragraphs','tables','selection'].includes(String(scope))) {
      throw new Error('未知的 PDF AST 读取范围');
    }
    type Paragraph = ReturnType<typeof groups>[number] & {page:number; pageId:string};
    const include = (group:Paragraph) => request.nodeId!==undefined && !group.parts.some(p=>p.selection?.nodeId===request.nodeId
      || p.nativeSources?.some(source=>source.selection?.nodeId===request.nodeId)) || push(group);
    const privateWidgets=new Set<string>();
    if(scope==='annotations') for(const field of structure.formFields??[]) {
      if(sensitiveField(field)) for(const widget of field.widgets??[]) privateWidgets.add(widget.ref??widget.id);
    }
    const regions=request.regions!==undefined ? paragraphRegions<Paragraph>(request.regions==='body',include,outlineHeadings(structure.outline)) : undefined;
    pageLoop: for (const page of pages) {
      options.signal?.throwIfAborted();
      const pageNode = pdfPageAt(ast.pages,page);
      const meta = {page,pageId:pageNode.meta.nodeId,label:structure.pageLabels?.[page-1]?.label ?? String(page)};
      const annotations = structure.pageAnnotations.get(page) ?? [];
      visited.push(page);
      const selected=pdfPageAt(doc.pages,page);
      const matrix=pdfPageUserSpaceTransform(selected);
      const toUser=pdfPageToUserTransform(selected);
      const rect=request.rect!==undefined && request.space==='user'
        ? transformedRect(request.rect,matrix) : request.rect;
      const inside=within(rect);
      const point=byPoint?pagePoint(request,matrix):undefined;
      const size=pdfPageViewportSize(selected);
      coverage.push({...meta,space:'page',unit:'pt',cropBox:selected.cropBox,rotation:selected.rotation,userUnit:selected.userUnit,
        ...size,userToPage:matrix,pageToUser:toUser,rect,...(point?{point,order:'front-to-back'}:{})});
      if(point && !(point[0]>=0 && point[0]<=size.width && point[1]>=0 && point[1]<=size.height))continue;
      if (scope==='annotations') {
        for (const annotation of annotations) {
          const pageRect=annotationBounds(annotation.rect,matrix);
          if(!overlaps(rect,pageRect)) continue;
          const mask=annotation.subtype==='Widget' && privateWidgets.has(annotation.ref??annotation.id);
          const visible=mask?widgetSummary(annotation):options.bindAttachment?
            bindPdfFileAnnotation(annotation,options.bindAttachment):annotation;
          if(!push({...meta,rect:pageRect,annotation:visible,handle:handle(annotation.ref)})) break pageLoop;
        }
        continue;
      }
      let result: PdfPageInterpretation;
      const visible=new Set<string>();
      const layerEvidence=(type:string,item:{layerSources?:import('../pdfTypes.js').PdfLayerSource[]})=>{
        if(!layers) return {};
        const conditions=item.layerSources;
        const visibleByDefault=conditions?.every(c=>c.visibleByDefault) ?? visible.has(layerIdentity(type,item));
        const shown=conditions?.every(c=>c.visible) ?? (layers.mode==='visible'||visibleByDefault);
        return {layerProjection:{usage:layers.usage,mode:layers.mode,visibility:layers.visibility,visibleByDefault,
          visible:shown,...(!shown?{reason:'optional-content'}:{}),readOnly:true}};
      };
      try {
        const geometry=sources||scope==='objects'||scope==='selection' ? 'hit':'layout';
        if(layers) {
          const baseline=interpretPdfPage(options.filePath ?? '',doc,selected,undefined,options.environmentBonds,undefined,geometry,undefined);
          if (!('textItems' in baseline) || baseline.unreadableContent) throw new Error('无法确定默认图层可见性');
          for (const [kind,entries] of [['text',baseline.textItems],['image',baseline.images],['path',baseline.pathHits],['form',baseline.formHits]] as const)
            for (const item of entries??[]) visible.add(layerIdentity(kind,item));
          options.signal?.throwIfAborted();
        }
        // Printed content owns the grid. A field value or comment appearance
        // can coincide with a cell but must never become a second paper label.
        const projection=scope==='tables'||options.exportText?{...layers,forms:false,comments:false}:layers;
        const interpreted=interpretPdfPage(options.filePath ?? '',doc,selected,undefined,options.environmentBonds,projection,geometry,undefined);
        if (!('textItems' in interpreted)) throw new Error('PDF 页面内容无法完整读取');
        if (interpreted.unreadableContent) throw new Error('PDF 页面内容无法完整读取 · '+interpreted.unreadableContent);
        for(const issue of interpreted.diagnostics??[]) if(contentDiagnostics.length<100) contentDiagnostics.push(issue);
        result=interpreted;
      } catch(error) {
        options.signal?.throwIfAborted();
        if (scope==='selection') throw error;
        errors.push({page,reason:error instanceof Error ? error.message : '无法解释页面'});
        unreadable.push(page);
        continue;
      }
      const contents=pageNode.dict.entries.Contents;
      const hasContents=isList(contents)||typeof contents==='string' ? contents.length>0
        : contents!==null && typeof contents==='object';
      if (!result.textItems.length && !result.images?.length && !result.operations?.length && !annotations.length
        && !hasContents) emptyPages.push(page);
      const ordered=orderPdfPageText(selected,result.textItems,structure.logicalStructure,result.operations,request.order==='geometry');
      const textItem=(run:Run)=>{
        const box=bounds(run);
        const language=run.language ?? (run.structureElementId?languages.get(run.structureElementId):undefined) ?? structure.documentLanguage;
        return {...meta,...run,...layerEvidence('text',run),source:run.source ?? 'native',order:request.order ?? 'reading',
          ...(language?{language}:{}),...(toUser && box[2]>box[0] && box[3]>box[1]?{userRect:transformedRect(box,toUser)}:{}),
          evidence:ordered.readingOrder};
      };
      const runs:Run[]=(request.order==='drawing'?result.textItems:ordered.items).filter((run:Run)=>scope==='tables'||inside(run))
        .filter((item:Run)=>request.sourceType===undefined || request.sourceType===textSource(item))
        .map((item:Run)=>describeRun(item,!!options.readOnly,doc.glyphDetails));
      if(options.exportText){
        const offsets:number[]=[];
        const text=composePdfPageText(runs,(_:Run,index:number,start:number)=>{offsets[index]=start});
        const contents={...meta,text,readingOrder:ordered.readingOrder,images:result.images?.length??0};
        if(options.exportText==='plain'){
          if(!push(contents))break pageLoop;
          continue;
        }
        const elements=structure.logicalStructure?.elements??[];
        const tagged=groups(runs,elements,true);
        const {cells,diagnostics}=tableCells((structure.logicalStructure??{}),(structure.formFields??[]),page,meta.pageId,
          result.renderOps,runs,tagged,paragraphFlow,box=>transformedRect(box,matrix),true);
        const paragraphs=groups(runs,elements,false);
        const spans=runs.map((run,index)=>{
          const {text,sourceType,astSelection,contentSource,nativeSources,readingColumn,readingLine,language,rect,
            structureElementId,transform,style,fontName,fontSize,glyphs,clusters,ocrRecognition}=textItem(run);
          const start=offsets[index]??0;
          const preceding=runs[index-1];
          const prevEnd=preceding ? (offsets[index-1]??0)+preceding.text.length:0;
          return {text,sourceType,selection:astSelection,origin:contentSource,nativeSources,readingColumn,readingLine,
            language,rect,structureElementId,transform,style,fontName,fontSize,glyphs,clusters,ocrRecognition,
            start,end:start+run.text.length,separatorBefore:contents.text.slice(prevEnd,start)};
        });
        if(!push({...contents,spans,paragraphs,cells,tableWarnings:diagnostics}))break pageLoop;
        continue;
      }
      if (scope==='selection') return {
        ...(request.point!==undefined ? {hit:pointCandidates(request,selected,runs,annotations,structure.formFields??[],
          result.hiddenAnnotations??new Set<string>(),matrix,!!options.readOnly)}:{}),pages:[{pageNumber:page,textItems:runs,annotations,images:result.images,
        pathHits:result.pathHits,formHits:result.formHits}],formFields:structure.formFields};
      if (sources || scope==='objects') {
        const labels=new Set<string>();
        if(sources) {
          for(const run of runs) if(!push(textItem(run))) break pageLoop;
          for(const item of result.textItems) if(item.vectorAlternative) {
            const {streamRef,operatorIndex}=item.vectorAlternative;
            labels.add(streamRef+'/'+operatorIndex);
          }
        }
        const clipImpacts=new Map<string,Request>();
        // A form's bounding box is not paint. Hit-test leaves before sorting and pagination.
        const objects=pageObjects(result);
        const hitContext=options.hitContext;
        const matches=point && hitContext ? Array.from(objects).filter(object=>{
          if (object.type==='form') return false;
          options.signal?.throwIfAborted();
          return pdfObjectPoint(hitContext,point,object.item);
        }).sort((a,b)=>paintOrder(b)-paintOrder(a)) : objects;
        for (const {type,item} of matches) {
          if (request.imageResource!==undefined && (type!=='image' || item.resourceId!==request.imageResource
            || request.imageInstance!==undefined && item.occurrenceId!==request.imageInstance)) continue;
          const originalBounds=objectBounds(item);
          let box=originalBounds;
          if (box && type==='image' && item.formPath) {
            for (const edge of item.formPath.calls) {
              const bounds=transformedRect(edge.bbox,edge.matrix);
              box=[Math.max(itemAt(box, 0),itemAt(bounds, 0)),Math.max(itemAt(box, 1),itemAt(bounds, 1)),
                Math.min(itemAt(box, 2),itemAt(bounds, 2)),Math.min(itemAt(box, 3),itemAt(bounds, 3))];
            }
            if (itemAt(box, 0)>=itemAt(box, 2) || itemAt(box, 1)>=itemAt(box, 3)) continue;
          }
          const clips=type==='image' ? item.hitClips : item.clips;
          if (box && clips?.length) {
            for (const clip of clips) {
              const extent=objectBounds(clip);
              if (extent) box=[Math.max(itemAt(box, 0),itemAt(extent, 0)),Math.max(itemAt(box, 1),itemAt(extent, 1)),
                Math.min(itemAt(box, 2),itemAt(extent, 2)),Math.min(itemAt(box, 3),itemAt(extent, 3))];
            }
            if (itemAt(box, 0)>=itemAt(box, 2) || itemAt(box, 1)>=itemAt(box, 3)) continue;
          }
          if (!overlaps(rect,box)) continue;
          const source=type==='image' ? item.editTarget ?? item.astSelection : item.source;
          const calls=type==='image' ? item.formPath?.calls : item.source.formPath?.calls;
          const occurrenceId=(type==='image' ? item.occurrenceId : undefined) ?? [meta.pageId,type,...(calls??[]).map((call:{nodeId:string})=>call.nodeId),
            type==='image' ? undefined : item.source.streamIndex,source?.nodeId,type==='image' ? undefined : item.source.paintOrder].join('/');
          if(sources) {
            if(type==='form' || !box || itemAt(box, 2)<=itemAt(box, 0) || itemAt(box, 3)<=itemAt(box, 1)) continue;
            const detail=type==='image' ? {sourceType:'image',reason:'image',resourceId:item.resourceId,
              nodeId:source?.nodeId,evidence:{kind:'image-placement',width:item.width,height:item.height}} : unlabelledOutlines(item,labels);
            if(!detail || request.sourceType!==undefined && request.sourceType!==detail.sourceType) continue;
            if(!push({...meta,...detail,occurrenceId,rect:box,userRect:toUser && transformedRect(box,toUser),
                  readOnly:true,actions:[]}))break pageLoop;
            continue;
          }
          const restriction=options.readOnly ? 'read-only' :
            source?.continued || calls?.some(call=>call.continued) ? 'continued-stream'
            : type!=='image' && calls?.length ? 'nested-form-content'
            : type==='image' && !item.editTarget && !item.replacementTarget ? 'no-image-instance'
            : !source?.nodeId ? 'no-native-target' : undefined;
          const clipEffects: Request[]=[];
          for(const clip of clips??[])if(clip.source?.nodeId){
            const {nodeId}=clip.source;
            if(!clipImpacts.has(nodeId)){
              try{
                const effect=inspectPdfClipImpact(ast.model,{pageNumber:page,target:clip.source});
                clipImpacts.set(nodeId,{...effect,source:clip.source,readOnly:!!options.readOnly});
              } catch{
                clipImpacts.set(nodeId,{source:clip.source,readOnly:true,reason:'unbounded-or-shared-clip'});
              }
            }
            const effect=clipImpacts.get(nodeId);
            if(effect)clipEffects.push(effect);
          }
          const definition=type==='image'?item.definition:undefined;
          const definitionHandle=definition ? handle(definition.objectNumber+':'+definition.generationNumber) : undefined;
          if (!push({...meta,type,item,...layerEvidence(type,item),rect:box,...(clipEffects.length?{clipEffects}:{}),
              ...(definitionHandle?{definitionHandle}:{}),
              ...(type==='image' && item.astSelection ? {occurrenceHandle:item.astSelection}:{}),
              ...(box!==originalBounds?{originalBounds,boundary:'clip-bounds'}:{}),occurrenceId,
              ...(restriction?{readOnly:true,reason:restriction}:{})})) break pageLoop;
        }
      } else if(scope==='tables') {
        const tagged=groups(runs,(structure.logicalStructure?.elements??[]),true);
        const {cells,diagnostics}=tableCells((structure.logicalStructure??{}),(structure.formFields??[]),page,meta.pageId,
          result.renderOps,runs,tagged,paragraphFlow,box=>transformedRect(box,matrix),!!options.readOnly);
        sequence(page,cells);
        if(!cells.length && runs.length) {
          const reason=runs.some(run=>/[.·…]{3,}/u.test(run.text))?'directory-leaders':
            new Set(runs.map(run=>run.readingLine)).size<3?'too-few-rows':'insufficient-column-evidence';
          const candidates=runs.filter(inside).slice(0,500);
          diagnostics.push({id:meta.pageId,code:'no-reliable-grid',reason,
            ...(candidates.length?{candidateRect:[Math.min(...candidates.map(r=>bounds(r)[0])),
              Math.min(...candidates.map(r=>bounds(r)[1])),Math.max(...candidates.map(r=>bounds(r)[2])),
              Math.max(...candidates.map(r=>bounds(r)[3]))],moreCandidates:candidates.length===500}:{})});
          // Do not attribute unclassified fragments to a selected column, cell or table.
          if(!tableColumn && !tableRow && request.tableId===undefined && !options.tableExport) {
            for(const run of runs) {
              if(!inside(run) || request.nodeId!==undefined && run.astSelection?.nodeId!==request.nodeId) continue;
              if(fragments.length>=Math.min(limit,16)) { moreFragments=true; break; }
              const chars=Array.from(run.text.slice(0,256)).slice(0,128).join('');
              fragments.push({page,reason:'no-reliable-grid',text:chars,...optionalField('selection', run.astSelection),
                readOnly:true,rect:bounds(run),truncated:chars.length<run.text.length});
            }
          }
        }
        for(const problem of diagnostics.slice(0,100)) tableWarnings.push({page,...problem});
        for(const cell of cells) {
          if(request.combineContinuations===true && cell.repeatedHeader) continue;
          if(request.tableId!==undefined && request.tableId!==(request.combineContinuations===true?cell.logicalTable:cell.table)) continue;
          if(tableRow && (cell.rowIndex>tableRow||tableRow>=cell.rowIndex+cell.rowSpan)) continue;
          if(tableColumn && (cell.columnIndex>tableColumn||tableColumn>=cell.columnIndex+cell.columnSpan)) continue;
          if(rect!==undefined && !overlaps(rect,cell.rect)) continue;
          if(request.nodeId!==undefined && !cell.parts.some(part=>{
            const p=part;
            return p.selection?.nodeId===request.nodeId || p.nativeSources?.some(s=>s.selection?.nodeId===request.nodeId);
          })) continue;
          if(!push({...meta,...cell,readingOrder:ordered.readingOrder})) break pageLoop;
        }
      } else if (scope==='paragraphs') {
        const blocks=groups(runs,(structure.logicalStructure?.elements ?? []),false,request.grouping==='lines')
          .map(group=>{
            const source=ordered.readingOrder;
            const low=group.confidence==='low'||source.reason==='conflicting-tags';
            const targets=group.parts.filter(p=>'editTarget' in p && p.editTarget).length;
            const assessment={extractable:group.text.length>0,structure:group.evidence==='structure'?group.confidence:
                source.reason==='conflicting-tags'?'conflict':'unverified',
              nativeEditable:targets===0?'none':targets===group.parts.length?'all':'partial',
              allowed:targets?['read','select-source','edit-exact-source']:['read','select-source'],
              reason:source.reason==='conflicting-tags'?'conflicting-tags':group.parts.find(p=>p.groupingConflict)?.groupingConflict??
                (low?'separated-cells':group.evidence==='structure'?'structure-owner':group.column?'repeated-gutter':'baseline-and-spacing'),
              ...(low?{candidates:group.parts.map(p=>({start:p.groupStart,end:p.groupEnd,selection:p.selection,bounds:p.bounds}))}:{})};
            return {...meta,...group,...(low?{confidence:'low'}:{}),assessment,readingOrder:source};
          });
        if (regions) {
          if (!regions({...meta,...pdfPageViewportSize(selected),blocks})) break pageLoop;
        } else if (!blocks.every(include)) break pageLoop;
      } else if (match) {
        const mapped=runs.map(run=>normalized(run.text,request.normalize));
        const hits=searchPdfPageText(runs.map((run,index)=>({...run,text:itemAt(mapped, index).text})),match,offset+limit+1);
        for(const hit of hits.hits) {
          const [first,start,last,end]=hit.range;
          const from=itemAt(mapped, first).start(start),to=itemAt(mapped, last).end(end);
          const parts = runs.slice(first,last+1).map((run,index)=>
            searchPart(run,index===0?from:0,first+index===last?to:run.text.length));
          if (!push({...meta,...hit,range:[first,from,last,to],parts})) break pageLoop;
        }
      } else {
        for (const run of runs) {
          if (!push(textItem(run))) break pageLoop;
        }
      }
    }
    if (!more) regions?.();
  }
  options.signal?.throwIfAborted();
  return {items,offset,unreadable,errors,coverage,visited,emptyPages,
    ...(contentDiagnostics.length?{contentDiagnostics}:{}),
    ...(scope==='tables'?{tableWarnings,...(fragments.length?{fragments,moreFragments,
      fragmentQuery:{scope:'paragraphs',grouping:'lines',page:itemAt(fragments, 0).page}}:{})}:{}),
    ...(request.label!==undefined?{candidatePages:pages}:{}),
    complete:!more && !unreadable.length,...(more?{nextOffset:offset+items.length}:{})};
}
