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
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { itemAt, isList } from '@mokrew/contracts/field-values';
import type { PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { writeObject, writeTrailerDict, fileIdentifiers } from '@mokrew/document/pdf/document/pdfIncrementalUpdate';
import { isPdfDict, isPdfRef, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';

type Ref = {kind:'ref'; objectNumber:number; generationNumber:number};
type Body = {ref:Ref; value:PdfValue};
type Page = {objects:Body[]; shared:number[]; bytes:number; contentStart:number; contentLength:number};
const sum=(code:Buffer[])=>code.reduce((n,b)=>n+b.length,0);
const field=(n:number)=>String(n).padStart(10,'0');
const latin=(s:string)=>Buffer.from(s,'latin1');
const ref=(objectNumber:number):Ref=>({kind:'ref',objectNumber,generationNumber:0});
function entries(value:unknown):Record<string,PdfValue> {
  return isPdfDict(value)?(value).entries:{};
}
function linked(value:unknown) {
  const refs:Ref[]=[];
  const pending=[value];
  while(pending.length){
    const next=pending.pop();
    if(isPdfRef(next))refs.push(next);
    else if(isList(next))for(const item of next)pending.push(item);
    else if(isPdfDict(next))for(const item of Object.values(entries(next)))pending.push(item);
    else if(isPdfStream(next))pending.push((next).dict);
  }
  return refs;
}
// Annex F needs page-specific, shared and document-level objects in separate sections.
// The full rewriter already flattened inheritance and created one fresh reference per object.
// Only those new identities receive physical numbers. No live AST or content stream is patched.
function plan(objects:Body[],root:Ref) {
  const object=(r:Ref)=>itemAt(objects, r.objectNumber-1);
  const catalog=object(root);
  const pagesRef=entries(catalog.value).Pages;
  if(!isPdfRef(pagesRef))throw new Error('线性化要求页树完整。');
  const tree=object(pagesRef);
  const kids=entries(tree.value).Kids;
  if(!isList(kids)||!kids.length||!kids.every(isPdfRef))throw new Error('线性化要求页树完整。');
  const pages=kids.map(object);
  if(new Set(pages).size!==kids.length || pages.some(p=>pdfNameValue(entries(p.value).Type)!=='Page'))
    throw new Error('快速 Web 查看要求每个页面都有独立的页面对象。');
  const blocked=new Set([...pages,tree,catalog]);
  const access=(values:unknown[])=>{
    const seen=new Set<Body>();
    const append=(v:unknown)=>{for(const key of linked(v)){const item=object(key);if(!blocked.has(item))seen.add(item)}};
    for(const value of values)append(value);
    for(const item of seen)append(item.value);
    return [...seen];
  };
  const docs=entries(catalog.value);
  const early=access([docs.AcroForm,docs.OpenAction,docs.ViewerPreferences,docs.Threads,...pages.map(p=>entries(p.value).Thumb)]);
  for(const body of early)blocked.add(body);
  // Structural destinations of outline items can also belong to page annotation graphs.
  const outlines=access([docs.Outlines]).filter(item=>{
    const type=pdfNameValue(entries(item.value).Type);
    return type!=='StructTreeRoot'&&type!=='StructElem';
  });
  for(const body of outlines)blocked.add(body);
  const owners=new Map<Body,number>();
  const edges=new Map<Body,Body[]>();
  let count=0;
  const dependencies=pages.map(page=>{
    const seen=new Set([page]);
    for(const item of seen){
      if(++count>1_000_000)throw new RangeError('PDF 首页和共享资源过多。');
      owners.set(item,(owners.get(item)??0)+1);
      let links=edges.get(item);
      if(!links){
        links=linked(item.value).map(object).filter(child=>!blocked.has(child));
        edges.set(item,links);
      }
      for(const child of links)seen.add(child);
    }
    return seen;
  });
  const first=itemAt(dependencies, 0);
  const later=objects.filter(o=>!first.has(o)&&(owners.get(o)??0)>1);
  const others=objects.filter(o=>!owners.has(o)&&(!blocked.has(o)||o===tree));
  const groups=[...first,...later];
  const groupIndex=new Map(groups.map((body,i)=>[body,i] as const));
  const sections:Page[]=dependencies.map((deps,index)=>{
    const shared:number[]=[],objects:Body[]=[];
    for(const item of deps){
      const group=groupIndex.get(item);
      if(index && group!==undefined)shared.push(group);else objects.push(item);
    }
    return {objects,shared,bytes:0,contentStart:0,contentLength:0};
  });
  return {catalog,sections,groups,later,others,early,outlines};
}
// Keep columns byte aligned. The header records the actual minimum for delta columns.
// A constant column consumes no bytes.
function column(values:number[],absolute=false) {
  const min=absolute?0:values.reduce((least,n)=>Math.min(least,n),itemAt(values, 0));
  const range=values.reduce((max,n)=>Math.max(max,n-min),0);
  const size=range===0?0:range<=255?1:range<=65535?2:4;
  const bytes=Buffer.alloc(size*values.length);
  if(size)values.forEach((n,i)=>bytes.writeUIntBE(n-min,i*size,size));
  return {min,bits:size*8,bytes};
}

function hints(pages:Page[],widths:number[],pageOffset:number,sharedOffset:number,sharedNumber:number,outline:number[]) {
  const objects=column(pages.map(p=>p.objects.length));
  const lengths=column(pages.map(p=>p.bytes));
  const contentStarts=column(pages.map(p=>p.contentStart));
  const contentSizes=column(pages.map(p=>p.contentLength));
  const counts=column(pages.map(p=>p.shared.length),true);
  const identifiers=column(pages.flatMap(p=>p.shared),true);
  const groupSizes=column(widths);
  const pageHeader=Buffer.alloc(36);
  pageHeader.writeUInt32BE(objects.min,0);
  pageHeader.writeUInt32BE(pageOffset,4);
  pageHeader.writeUInt16BE(objects.bits,8);
  pageHeader.writeUInt32BE(lengths.min,10);
  pageHeader.writeUInt16BE(lengths.bits,14);
  pageHeader.writeUInt32BE(contentStarts.min,16);
  pageHeader.writeUInt16BE(contentStarts.bits,20);
  pageHeader.writeUInt32BE(contentSizes.min,22);
  pageHeader.writeUInt16BE(contentSizes.bits,26);
  pageHeader.writeUInt16BE(counts.bits,28);
  pageHeader.writeUInt16BE(identifiers.bits,30);
  pageHeader.writeUInt16BE(4,34);
  const pageTable=[pageHeader,objects.bytes,lengths.bytes,counts.bytes,identifiers.bytes,contentStarts.bytes,contentSizes.bytes];
  // Each group describes one object. No object signatures are stored.
  const sharedHeader=Buffer.alloc(24);
  sharedHeader.writeUInt32BE(sharedNumber,0);
  sharedHeader.writeUInt32BE(sharedOffset,4);
  sharedHeader.writeUInt32BE(itemAt(pages, 0).objects.length,8);
  sharedHeader.writeUInt32BE(widths.length,12);
  sharedHeader.writeUInt32BE(groupSizes.min,18);
  sharedHeader.writeUInt16BE(groupSizes.bits,22);
  const tables=[...pageTable,sharedHeader,groupSizes.bytes,Buffer.alloc(Math.ceil(widths.length/8))];
  const dict:Record<string,number>={S:sum(pageTable)};
  if(outline.length){
    dict.O=sum(tables);
    const table=Buffer.alloc(16);
    outline.forEach((n,i)=>table.writeUInt32BE(n,i*4));
    tables.push(table);
  }
  if(sum(tables)>32*1024*1024)throw new RangeError('PDF 线性化提示表过大。');
  return {kind:'stream' as const,dict:{kind:'dict' as const,entries:dict},data:Buffer.concat(tables)};
}

export function createLinearizedPdf(objects:Body[],root:Ref,info?:Ref,version='1.7',previousId?:string){
  if(!/^(?:1\.[0-7]|2\.0)$/u.test(version))throw new Error('Unsupported PDF output version');
  const {catalog,sections,groups,later,others,early,outlines}=plan(objects,root);
  const first=itemAt(sections, 0);
  const tail=[...sections.slice(1).flatMap(p=>p.objects),...later,...others,...outlines];
  if(tail.length+first.objects.length+early.length+1!==objects.length)throw new Error('PDF 线性化对象未能唯一归类。');
  // Later page objects are numbered first. Their xref at EOF is reached from
  // the forward /Prev pointer of the initial xref, which owns the high numbers.
  const begin=tail.length+1;
  const linear=ref(begin),hint=ref(begin+2+early.length);
  tail.forEach((item,i)=>item.ref.objectNumber=i+1);
  catalog.ref.objectNumber=begin+1;
  early.forEach((item,i)=>item.ref.objectNumber=begin+2+i);
  first.objects.forEach((item,i)=>item.ref.objectNumber=hint.objectNumber+1+i);
  const encoded=new Map(objects.map(body=>[body,writeObject(body.ref,body.value)]));
  const encodedBody=(item: Body)=>{
    const bytes=encoded.get(item);
    if(!bytes)throw new Error('线性化页引用了未编码的对象。');
    return bytes;
  };
  const chunks=(items:Body[])=>items.map(encodedBody);
  for(const page of sections){
    const contents=new Set(linked(entries(itemAt(page.objects, 0).value).Contents));
    for(const body of page.objects){
      const start=page.bytes;
      page.bytes+=encodedBody(body).length;
      if(contents.has(body.ref)){
        if(!page.contentLength)page.contentStart=start;
        page.contentLength=page.bytes-page.contentStart;
      }
    }
  }
  const id=fileIdentifiers(chunks(objects),previousId);
  const trailer={Size:objects.length+3,Root:root,...(info?{Info:info}:{}),ID:id};
  const header=latin('%PDF-'+(Number(version)<1.2?'1.2':version)+'\n%\xE2\xE3\xCF\xD3\n');
  const widths=groups.map(item=>encodedBody(item).length);
  const firstPage=itemAt(first.objects, 0).ref.objectNumber;
  const layout=(length:number,position:number,size:number,end:number,t:number)=>latin(
    linear.objectNumber+' 0 obj\n<< /Linearized 1 /L '+field(length)+' /H ['+field(position)+' '+field(size)+'] /O '+firstPage+' /E '+field(end)+' /N '+sections.length+' /T '+field(t)+' >>\nendobj\n');
  const offsets=new Map<number,number>();
  const row=(n:number)=>field(offsets.get(n)??0)+' 00000 n \n';
  const headTable=(prev:number)=>latin('xref\n'+begin+' '+(trailer.Size-begin)+'\n'+
    Array.from({length:trailer.Size-begin},(_,i)=>row(i+begin)).join('')+
    'trailer\n'+writeTrailerDict(trailer).slice(0,-2)+'/Prev '+field(prev)+' >>\nstartxref\n0\n%%EOF\n');
  // Reserve fixed-width decimal fields. Neither /Prev nor /L may shift later offsets.
  const windowStart=header.length+layout(0,0,0,0,0).length;
  offsets.set(begin,header.length);
  const catalogOffset=windowStart+headTable(0).length;
  offsets.set(catalog.ref.objectNumber,catalogOffset);
  const doc=chunks([catalog,...early]);
  let hintPosition=catalogOffset+itemAt(doc, 0).length;
  for(const item of early){offsets.set(item.ref.objectNumber,hintPosition);hintPosition+=encodedBody(item).length;}
  offsets.set(hint.objectNumber,hintPosition);
  // Hint table offsets omit the hint stream itself. Xref offsets include it.
  const sharedStart=sections.reduce((n,p)=>n+p.bytes,hintPosition);
  const outline=outlines.length?[itemAt(outlines, 0).ref.objectNumber,sharedStart+sum(chunks(later))+sum(chunks(others)),outlines.length,sum(chunks(outlines))]:[];
  const stream=writeObject(hint,hints(sections,widths,hintPosition,later.length?sharedStart:0,later[0]?.ref.objectNumber??0,outline));
  const start=hintPosition+stream.length;
  let cursor=start;
  for(const body of [...first.objects,...tail]){
    offsets.set(body.ref.objectNumber,cursor);
    cursor+=encodedBody(body).length;
  }
  const mainStart=cursor;
  const mainHeading='xref\n0 '+begin+'\n';
  const main=latin(mainHeading+'0000000000 65535 f \n'+tail.map(item=>row(item.ref.objectNumber)).join('')+
    'trailer\n'+writeTrailerDict({Size:begin,ID:id})+'\nstartxref\n'+windowStart+'\n%%EOF\n');
  const fileLength=mainStart+main.length;
  if(fileLength>256*1024*1024)throw new RangeError('线性化后的 PDF 超出输出大小限制。');
  const dictionary=layout(fileLength,hintPosition,stream.length,start+first.bytes,mainStart+mainHeading.length-1);
  return Buffer.concat([header,dictionary,headTable(mainStart),...doc,stream,...chunks(first.objects),...chunks(tail),main]);
}
