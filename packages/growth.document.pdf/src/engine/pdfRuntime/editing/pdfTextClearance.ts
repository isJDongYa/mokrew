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
import { isQuad } from '@mokrew/contracts/pdf-values';
import { omitUndefined, itemAt } from '@mokrew/contracts/field-values';
import { pdfPageAt } from '@mokrew/document/pdf/document/pdfPageTree';
import { isPdfDict } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfEnvironment } from '../pdfTypes.js';
import { interpretPdfPage } from '../content/pdfPageInterpreter.js';
import { createParsedPdfDocumentFromModel } from '../document/pdfParsedDocument.js';
import { pdfPageUserSpaceTransform,pdfPageViewportSize } from '../geometry/pdfPageGeometry.js';
import {readPdfAstContentStream} from '../document/pdfDocumentAst.js';
import type { createPdfDocumentAst } from '../document/pdfDocumentAst.js';

type Ast=ReturnType<typeof createPdfDocumentAst>;
type Target={streamObjectNumber:number;streamGenerationNumber:number;operatorIndex:number;textOperandIndex:number};
type Command={kind:string;pageNumber:number;target:Target;flow?:string;text?:string;width?:number;scaleGlyphs?:boolean;replacement?:{missingOnly?:boolean}};
type Point=[number,number];
type Quad=Point[];
type Ink={matrix:number[];box:number[]};
type Glyph={baseline:Point;endPoint:Point;emTop:Point;origin:Point;ink?:Ink;column?:Quad};
type Item=import('../pdfTypes.js').PdfTextItemSnapshot;
type Shape={matrix:number[];points:number[];stroke?:{width:number};fill?:string};
type Blocker={kind:string;quad:Quad;index:number;outline?:boolean};
const transform=(m:number[],x:number,y:number):Point=>[itemAt(m, 0)*x+itemAt(m, 2)*y+itemAt(m, 4),itemAt(m, 1)*x+itemAt(m, 3)*y+itemAt(m, 5)];
const rect=([x=0,y=0,u=1,v=1]:number[],m:number[])=>[transform(m,x,y),transform(m,u,y),transform(m,u,v),transform(m,x,v)];
const field=(g:Glyph):Quad=>{
  if (g.column) return g.column;
  const [x,y]=g.baseline,[u,v]=g.endPoint;
  const a=g.emTop[0]-g.origin[0],b=g.emTop[1]-g.origin[1];
  return [[x-.2*a,y-.2*b],[u-.2*a,v-.2*b],[u+.8*a,v+.8*b],[x+.8*a,y+.8*b]];
};
const ink=(g:Glyph)=>g.ink?rect(g.ink.box,g.ink.matrix):field(g);
const length=([x,y]:Point,[u,v]:Point)=>Math.hypot(x-u,y-v);
function overlaps(a:Quad,b:Quad) {
  for (const q of [a,b]) for (const k of [1,3]) {
    const first=itemAt(q, 0),last=itemAt(q,k),size=length(first,last);
    if (size<1e-8) continue;
    const nx=(first[1]-last[1])/size,ny=(last[0]-first[0])/size;
    const axis=([x,y]:Point)=>x*nx+y*ny;
    const s=a.map(axis),t=b.map(axis);
    if(Math.min(Math.max(...s),Math.max(...t))-Math.max(Math.min(...s),Math.min(...t))<=.01) return false;
  }
  return true;
}
function extent(shape:Shape) {
  let l=Infinity,b=Infinity,r=-Infinity,t=-Infinity;
  for (let i=0;i<shape.points.length;) {
    const op=shape.points[i++];
    for(let n=op===2?3:op===3?0:1;n>0;n--) {
      const x=shape.points[i++],y=shape.points[i++];
      if (x===undefined || y===undefined)return;
      l=Math.min(l,x);b=Math.min(b,y);r=Math.max(r,x);t=Math.max(t,y);
    }
  }
  if (!Number.isFinite(l))return;
  const pad=shape.stroke?Math.max(.05,shape.stroke.width*.5):0;
  return rect([l-pad,b-pad,r+pad,t+pad],shape.matrix);
}
function projection(ast:Ast,number:number,environmentBonds: PdfEnvironment | undefined) {
  const page=pdfPageAt(ast.model.getPages(),number);
  const doc={...createParsedPdfDocumentFromModel(ast.model),inspectLayerGeometry:true,agentReading:true,glyphDetails:true,measureInk:true};
  const result=interpretPdfPage('clearance.pdf',doc,page,undefined,environmentBonds,undefined,'hit',undefined);
  if (!('textItems' in result) || result.unreadableContent)throw new Error('无法核对页面内容与可用空间。');
  const items=result.textItems;
  for (const item of items) {
    if (item.writingMode!==1)continue;
    for (const [i,g] of (item.glyphPositions??[]).entries()) {
      const p=item.verticalGlyphs?.[i]?.points;
      if (isQuad(p))g.column=[[p[0],p[1]],[p[2],p[3]],[p[4],p[5]],[p[6],p[7]]];
    }
  }
  return {page,items,result};
}
function locate(item:Item,t:Target) {
  const src=item.contentSource;
  return src?.streamReference?.[0]===t.streamObjectNumber && src.streamReference[1]===t.streamGenerationNumber
    && src.operatorIndex===t.operatorIndex && src.textOperandIndex===t.textOperandIndex;
}
function moved(a:Item,b:Item) {
  return a.text!==b.text || !a.transform || !b.transform || a.transform.some((v,i)=>Math.abs(v-(b.transform?.[i] ?? Infinity))>.01);
}
function reject(page:number,start:number,end:number,g:Glyph,obstacle:Blocker):never {
  const conflict={page,start,end,unit:'UTF-16',glyph:ink(g),line:field(g),obstacle};
  const reason='第 '+page+' 页，字符位置 '+start+'–'+end+' 与'+obstacle.kind+'冲突。请缩短文字、调整文本框或选择其他空白区域。';
  throw Object.assign(new RangeError(reason),{code:'PDF_TEXT_COLLISION',conflict});
}

// Inspect a private, immutable AST candidate. This sees the actual compiled
// placement rules for TJ, fallback runs and dependent text, before publication.
export function verifyPdfTextClearance(before:Ast,after:Ast,cmd:Command,environmentBonds: PdfEnvironment | undefined) {
  const block=cmd.kind==='pdf.setTextBlockGeometry' && !cmd.scaleGlyphs && (cmd.text!==undefined || cmd.width!==undefined);
  const layout=cmd.kind==='pdf.reflowTextBlock';
  if (before===after || !(block || layout || cmd.kind==='pdf.replaceText' && cmd.flow!=='preserve-position' ||
    cmd.kind==='pdf.replaceTextWithFont' && cmd.replacement?.missingOnly)) return;
  if (after.model.objectReferences.unresolved.length>before.model.objectReferences.unresolved.length)
    throw new Error('候选 PDF 含新增未解析的对象引用，无法核对文字空间。');
  const number=cmd.pageNumber;
  const {items:previous}=projection(before,number,environmentBonds);
  const first=previous.findIndex(item=>locate(item,cmd.target));
  if (first<0) return;
  const {items,page,result}=projection(after,number,environmentBonds);
  const delta=items.length-previous.length;
  let oldCount=1;
  if (block) {
    const {streamObjectNumber:objectNumber,streamGenerationNumber:generationNumber,operatorIndex}=cmd.target;
    const source=readPdfAstContentStream(before,{kind:'ref',objectNumber,generationNumber});
    if (!source)throw new Error('无法定位原生文字块。');
    const nodes=source.nodes;
    const end=nodes.findIndex((node:{operator:string},i:number)=>i>operatorIndex && node.operator==='ET');
    while(first+oldCount<previous.length) {
      const src=itemAt(previous,first+oldCount).contentSource;
      if(!src || src.streamReference?.[0]!==objectNumber || src.streamReference?.[1]!==generationNumber || src.operatorIndex>=end)break;
      oldCount++;
    }
  }
  const last=first+oldCount+delta-1,old=itemAt(previous,first);
  const target=items.slice(first,last+1);
  const extentOf=(item:Item)=>old.writingMode===1?item.height:item.width;
  if (!target.length || !block && !layout && target.reduce((w,item)=>w+extentOf(item),0)<=extentOf(old)+.01) return;
  const changed=new Set<number>();
  for(let i=first;i<items.length;i++) if(i<=last || moved(itemAt(previous,i-delta),itemAt(items, i)))changed.add(i);
  const obstacles:Blocker[]=[];
  const {width,height}=pdfPageViewportSize(page);
  const edge={kind:'页面边界',index:0,quad:rect([0,0,width,height],[1,0,0,1,0,0])};
  for (const [index,item] of items.entries()) if (!changed.has(index) && item.paintsVisibleInk!==false) {
    for (const [i,glyph] of (item.glyphPositions??[]).entries()) {
      // A non-inking space can overlap a column in a mixed writing-mode file.
      // A visible outline still counts even if the character maps to space.
      if (!glyph.ink && item.advances?.[i]?.[0].trim()==='')continue;
      obstacles.push({kind:'相邻文字',index,quad:ink(glyph),outline:!!glyph.ink});
    }
  }
  for (const [kind,shapes] of [['矢量图形',result.pathHits],['表单对象',result.formHits]] as const) {
    for(const [index,shape] of ((shapes??[])).entries()) {
      const quad=extent(shape);
      if(quad)obstacles.push({kind,index,quad});
    }
  }
  for(const [index,image] of (result.images).entries()) {
    if (image.transform)obstacles.push({kind:'图片',index,quad:rect([0,0,1,1],image.transform)});
  }
  const annotations=after.model.resolve(page.dict.entries.Annots);
  if(Array.isArray(annotations))for(const [index,ref] of annotations.entries()) {
    const annotation=after.model.resolve(ref);
    if(!isPdfDict(annotation))continue;
    const box=after.model.resolve(annotation.entries.Rect);
    if(Array.isArray(box)&&box.length===4&&box.every((x):x is number=>typeof x==='number'&&Number.isFinite(x)))
      obstacles.push({kind:'批注或表单域',index,quad:rect(box,pdfPageUserSpaceTransform(page))});
  }
  let offset=0,checks=0;
  const excluded=new Map<number,Set<Blocker>>();
  for (const index of changed) {
    const item=itemAt(items, index),prior=itemAt(previous,index<=last?first+Math.min(index-first,oldCount-1):index-delta);
    const key=index;
    const cells=item.glyphPositions??[];
    if (!cells.length) throw new Error('无法核对字形空间。请保留原文或缩短内容。');
    if(!excluded.has(key)) {
      const backgrounds=new Set<Blocker>();
      for(const obj of obstacles) {
        if(obj.kind==='相邻文字')continue;
        // Existing backdrops remain valid if they already cover the entire run.
        const priorGlyphs=prior.glyphPositions??[];
        if (!priorGlyphs.length) continue;
        if ((obj.kind==='图片' || obj.kind==='矢量图形') &&
          priorGlyphs.every(g=>overlaps(ink(g),obj.quad))) backgrounds.add(obj);
        if (obj.kind==='批注或表单域' || obj.kind==='矢量图形' || obj.kind==='图片') {
          // A link or redaction already over the interior of the same run
          // cannot be a new obstacle when the run grows past its far edge.
          const a=itemAt(priorGlyphs, 0).baseline,b=itemAt(priorGlyphs,priorGlyphs.length-1).endPoint;
          const unit=length(a,b);
          if (!unit) continue;
          const span=obj.quad.map(([x,y])=>((x-a[0])*(b[0]-a[0])+(y-a[1])*(b[1]-a[1]))/unit);
          if (Math.max(...span)<=unit+.01 && priorGlyphs.some(g=>overlaps(field(g),obj.quad)) &&
            (item.glyphPositions??[]).every(g=>Math.abs((g.baseline[0]-a[0])*(b[1]-a[1])-
              (g.baseline[1]-a[1])*(b[0]-a[0]))<unit*.01))backgrounds.add(obj);
        }
      }
      excluded.set(key,backgrounds);
    }
    for (const [n,g] of cells.entries()) {
      const start=offset,end=offset+=(item.advances?.[n]?.[0].length??1);
      const former=prior.glyphPositions?.[n];
      if(former && length(former.baseline,g.baseline)<.001 &&
        length(former.endPoint,g.endPoint)<.001 && prior.advances?.[n]?.[0]===item.advances?.[n]?.[0])continue;
      const outline=ink(g),band=field(g);
      if([...outline,...band].some(([x,y])=>x<-.01 || y<-.01 || x>width+.01 || y>height+.01))reject(number,start,end,g,edge);
      for(const obj of obstacles) {
        if(++checks>3_000_000)throw new Error('超出相邻对象核对预算。请缩短文字或缩小选区。');
        if(excluded.get(key)?.has(obj) || !overlaps(outline,obj.quad) && !overlaps(band,obj.quad))continue;
        if(former && overlaps(ink(former),obj.quad) && length(former.baseline,g.baseline)<.001)continue;
        reject(number,start,end,g,obj);
      }
    }
  }
}

type Edit={operation?:string;pageNumber?:number;flow?:string;edits?:Edit[];replacement?:{missingOnly?:boolean}};
function glyphs(items:Item[]) {
  let cursor=0;
  return items.flatMap((run,order)=>{
    const entry=run.contentSource;
    return (run.glyphPositions??[]).map((g,i)=>{
      const text=run.advances?.[i]?.[0]??'';
      const start=cursor;
      cursor+=text.length;
      const source=run.sourceCodes?.[i];
      return {order,index:i,start,end:cursor,text,origin:g.origin,endPoint:g.endPoint,
        font:run.fontName,size:run.fontSize,code:source?.hex,gid:source?.gid,
        stream:entry?.streamReference,operator:entry?.operatorIndex,operand:entry?.textOperandIndex};
    });
  });
}
type Mark=ReturnType<typeof glyphs>[number];
const equivalent=(a:Mark,b:Mark)=>a.text===b.text && a.code===b.code && a.gid===b.gid && a.font===b.font && a.size===b.size;

// Generate the same bounded diff for the workbench and document_edit previews.
// A stable suffix is matched independently of operand splits and CID byte count.
export function pdfTextImpact(before:Ast,after:Ast,edit:Edit,environmentBonds: PdfEnvironment | undefined,signal:AbortSignal) {
  const edits=edit.operation==='batch'?edit.edits??[]:[edit];
  const types=new Set(['replaceText','replaceTextWithFont','reflowTextBlock','setTextBlockGeometry','setTextStyle','clearTextStyle']);
  if (!edits.length || edits.some(c=>!types.has(String(c.operation)) || !Number.isSafeInteger(c.pageNumber)))return;
  const pages=[...new Set(edits.map(c=>c.pageNumber).filter((number):number is number=>typeof number==='number'))];
  const changes:{page:number;kind:string;before?:Mark;after?:Mark;delta?:Point}[]=[];
  let affected=0,displaced=0,substitutions=0,maxShift=0;
  for (const page of pages) {
    signal.throwIfAborted();
    const a=glyphs(projection(before,page,environmentBonds).items);
    const b=glyphs(projection(after,page,environmentBonds).items);
    const fonts=new Set(a.map(g=>g.font));
    let left=0,right=0;
    while(left<Math.min(a.length,b.length)&&equivalent(itemAt(a, left),itemAt(b, left)))left++;
    while(right<Math.min(a.length,b.length)-left&&equivalent(itemAt(a,a.length-right-1),itemAt(b,b.length-right-1)))right++;
    const compare=(old?:Mark,next?:Mark)=>{
      const same=old && next && equivalent(old,next);
      const distance=old&&next?length(old.origin,next.origin):0;
      if(same && distance<.001 && length(old.endPoint,next.endPoint)<.001)return;
      const kind=!old?'insert':!next?'delete':same?'move':'replace';
      const delta:Point|undefined=old && next ? [next.origin[0]-old.origin[0],next.origin[1]-old.origin[1]] : undefined;
      if (distance>=.001) {displaced++;maxShift=Math.max(distance,maxShift)}
      if (next && (old ? old.font!==next.font : !fonts.has(next.font)))substitutions++;
      affected++;
      if(changes.length<1024)changes.push(omitUndefined({page,kind,before:old,after:next,delta}));
    };
    for(let i=0;i<left;i++)compare(a[i],b[i]);
    for(let i=left;i<Math.max(a.length,b.length)-right;i++)
      compare(i<a.length-right?a[i]:undefined,i<b.length-right?b[i]:undefined);
    for(let i=right;i>0;i--)compare(a.at(-i),b.at(-i));
  }
  return {affected,displaced,substitutions,maxShift,unit:'pt',offsetUnit:'UTF-16',order:'drawing',
    flows:edits.map(c=>c.flow??(c.replacement?.missingOnly?'missing-only':c.operation)),changes,truncated:changes.length<affected};
}
