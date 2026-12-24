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
import type { PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { readPdfDocumentContentStreamAst } from '../document/pdfDocumentContentAst.js';
import { collectPdfNamedDestinationContexts } from '../document/pdfDestinationStructure.js';
import { serializePdfNumber } from '@mokrew/document/pdf/document/pdfIncrementalUpdate';
import { isPdfDict, isPdfRef, isPdfStream, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { pdfAuthoredContentDraft } from './pdfAuthoredContentDraft.js';
import { samePdfRef } from './pdfSessionMutationValues.js';
import { maxPdfObjectNumber, pdfDict, pdfRef } from '@mokrew/document/pdf/syntax/pdfObjectValues';

type Ref=ReturnType<typeof pdfRef>;
type Entries=Record<string,PdfValue>;
type Dictionary={kind:'dict';entries:Entries};
type Change={ref:Ref;value:PdfValue};
type Transform={pageNumber:number;scale:number;dx?:number;dy?:number};
const key=(r:Ref)=>objectKey(r.objectNumber,r.generationNumber);
const ref=(v:unknown):v is Ref=>isPdfRef(v);
const dict=(v:unknown):v is Dictionary=>isPdfDict(v);
const parameters=new Map([['XYZ','xy-'],['FitH','y'],['FitBH','y'],['FitV','x'],['FitBV','x'],['FitR','xyxy']]);

export function validatePdfContentTransform({scale,dx=0,dy=0}:Transform) {
  if(!Number.isFinite(scale)||scale<=0||!Number.isFinite(dx)||!Number.isFinite(dy))
    throw new RangeError('请输入正的缩放比例和有限的水平、垂直位移。');
  if(scale===1 && !dx && !dy) throw new RangeError('页面内容的位置和大小未改变。');
}

// In default PDF user space, p' = scale * p + [dx,dy]. MediaBox, CropBox,
// Rotate and UserUnit never enter this matrix. Rect maps an existing AP into
// the transformed box, so its form matrix and resources must not change.
export function planPdfContentTransform(model:PdfDocumentModel,command:Transform) {
  validatePdfContentTransform(command);
  const {pageNumber,scale,dx=0,dy=0}=command;
  const pages=model.getPages();
  const page=pages[pageNumber-1];
  if(!page || !ref(page.pageRef)) throw new Error('无法确定页面对象。');
  const resolve=(v:unknown):unknown=>model.resolve(v);
  const checked=(v:unknown,offset=0)=>{
    const n=resolve(v);
    if(typeof n!=='number' || !Number.isFinite(n*scale+offset)) throw new Error('坐标或尺寸不能安全变换。');
    return n*scale+offset;
  };
  const array=(v:PdfValue | undefined)=>{
    const a=model.resolve(v);
    if(!isList(a)) throw new Error('页面几何数据不是数组。');
    return a;
  };
  const points=(v:PdfValue | undefined)=>{
    const a=array(v);
    if(a.length%2) throw new Error('坐标对不完整。');
    return a.map((p,i)=>checked(p,i%2?dy:dx));
  };
  const changes=new Map<string,Change>();
  const set=(r:Ref,v:PdfValue)=>changes.set(key(r),{ref:r,value:v});
  const entries={...page.dict.entries};
  if(entries.VP!==undefined || entries.B!==undefined)
    throw new Error('页面含测量视口或文章区域，无法安全地同步变换。');
  const members=entries.Annots===undefined?[]:array(entries.Annots);
  const owned=new Set<string>();
  for(const item of members) {
    if(!ref(item) || owned.has(key(item))) throw new Error('批注必须是独立的间接对象。');
    owned.add(key(item));
  }
  if(owned.size) for(const other of pages) {
    if(other===page || other.dict.entries.Annots===undefined) continue;
    if(array(other.dict.entries.Annots).some(a=>ref(a)&&owned.has(key(a))))
      throw new Error('同一批注由多个页面共享，请先拆分批注。');
  }
  for(const item of members) {
    const value=resolve(item);
    if(!ref(item)||!dict(value)) throw new Error('页面批注不可解析。');
    const e={...value.entries};
    if(e.P!==undefined && !samePdfRef(e.P,page.pageRef)) throw new Error('批注与页面归属不符。');
    if((Number(resolve(e.F))&128) || e.FixedPrint!==undefined)
      throw new Error('页面含锁定或固定打印位置的批注，已取消整个变换。');
    const box=points(e.Rect);
    if(box.length!==4) throw new Error('批注矩形不完整。');
    e.Rect=box;
    for(const k of ['QuadPoints','Vertices','L','CL']) if(e[k]!==undefined) e[k]=points(e[k]);
    for(const k of ['InkList','Path']) if(e[k]!==undefined) e[k]=array(e[k]).map(points);
    for(const k of ['LL','LLE','LLO']) if(e[k]!==undefined) e[k]=checked(e[k]);
    for(const k of ['RD','CO']) if(e[k]!==undefined) e[k]=array(e[k]).map(n=>checked(n));
    if(e.Border!==undefined) e.Border=array(e.Border).map((n,i)=>i<3?checked(n):array(n).map(x=>checked(x)));
    const style=resolve(e.BS);
    if(dict(style)) {
      const border={...style.entries,W:checked(style.entries.W??1)};
      if(style.entries.D!==undefined) Object.assign(border,{D:array(style.entries.D).map(n=>checked(n))});
      e.BS=pdfDict(border);
    }
    set(item,pdfDict(e));
  }

  // Surround the existing stream sequence with authored AST nodes. No other
  // page sharing these streams sees this transform, even before the first save.
  if(entries.Contents!==undefined && entries.Contents!==null) {
    const contents=isList(resolve(entries.Contents))?array(entries.Contents):[entries.Contents];
    let depth=0;
    for(const r of contents) {
      const v=resolve(r);
      if(!ref(r)||!isPdfStream(v)) throw new Error('页面内容流缺失。');
      const stream=readPdfDocumentContentStreamAst(model,v,{ref:r});
      for(const node of stream.nodes) {
        if(node.operator==='q') depth++;
        if(node.operator==='Q' && --depth<0) throw new Error('图形状态栈下溢，不能安全包裹内容。');
      }
    }
    if(depth) throw new Error('图形状态未闭合，不能安全包裹内容。');
    if(contents.length) {
      const last=maxPdfObjectNumber(model),start=pdfRef(last+1),end=pdfRef(last+2);
      set(start,pdfAuthoredContentDraft('q\n'+[scale,0,0,scale,dx,dy].map(serializePdfNumber).join(' ')+' cm\n'));
      set(end,pdfAuthoredContentDraft('\nQ\n'));
      entries.Contents=[start,...contents,end];
    }
  }
  set(page.pageRef,pdfDict(entries));

  // Only rewrite physical destinations targeting this object. Preserve null
  // coordinates, zoom, external page numbers, symbolic names and fit modes.
  const explicit=new Set<unknown>();
  const add=(v:unknown)=>{
    const a=resolve(v);
    if(isList(a) && isPdfRef(a[0]) && samePdfRef(a[0],page.pageRef)) explicit.add(a);
  };
  for(const entry of collectPdfNamedDestinationContexts(model)) {
    const value=resolve(entry.entryValue);
    add(dict(value)?value.entries.D:value);
  }
  const scan=(v:unknown)=>{
    if(isList(v)) { for(const element of v) scan(element);return; }
    if(!dict(v)) return;
    const e=v.entries;
    if(e.Dest!==undefined) add(e.Dest);
    if(e.OpenAction!==undefined) add(e.OpenAction);
    if(e.D!==undefined && pdfNameValue(resolve(e.S))==='GoTo') add(e.D);
    for(const entry of Object.values(e)) scan(entry);
  };
  for(const {value} of model.objects.values()) scan(value);
  function map(v:PdfValue):PdfValue {
    if(isList(v)) {
      if(explicit.has(v)) {
        const fit=pdfNameValue(resolve(v[1]));
        if(fit==='Fit'||fit==='FitB') return v;
        const axes=fit ? parameters.get(fit) : undefined;
        if(!axes || v.length!==axes.length+2) throw new Error('链接目标的视图参数不完整。');
        return v.map((p,i)=>i<2 || axes[i-2]==='-' || resolve(p)===null?p:checked(p,axes[i-2]==='x'?dx:dy));
      }
      const result=v.map(map);
      return result.some((item,i)=>item!==v[i])?result:v;
    }
    if(!dict(v)) return v;
    const e={...v.entries};
    let changed=false;
    for(const [k,entry] of Object.entries(e)) {
      const next=map(entry);
      if(next!==entry) {e[k]=next;changed=true;}
    }
    return changed?pdfDict(e):v;
  }
  if(explicit.size) {
    const incoming=model.objectReferences.incoming.get(key(page.pageRef))??[];
    const visited=new Set<string>();
    for(const {fromKey,from} of incoming) {
      if(!from || !fromKey || visited.has(fromKey)) continue;
      visited.add(fromKey);
      const current=changes.get(fromKey)?.value??model.objects.get(fromKey)?.value;
      if (current===undefined) continue;
      const next=map(current);
      if(next!==current) set(from,next);
    }
  }
  return {objects:[...changes.values()]};
}
