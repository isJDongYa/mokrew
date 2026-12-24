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
import { reader, shape, text, list, optional, flag } from '@mokrew/contracts/response-checks';
import { object, isObject, numbers, isList } from '@mokrew/contracts/field-values';
import { pdfPageAt } from '@mokrew/document/pdf/document/pdfPageTree';
import { paragraphRegions } from './pdfParagraphRegions.js';
import { readPdfSemanticAst } from './pdfSemanticAst.js';

type Ast=Parameters<typeof readPdfSemanticAst>[0];
type Options=Parameters<typeof readPdfSemanticAst>[2];
type Fields=Record<string,unknown>;
const rows=(input:unknown):Fields[]=>isList(input)?input.filter(isObject):[];
const readBlock=reader(shape({
  text,role:text,confidence:text,listItem:optional(flag),
  parts:list(shape({rect:numbers,selection:optional(isObject)})),
}),'PDF 段落');
const maxBytes=48*1024*1024;

// Source positions, glyph intervals and line separators are measured in the
// same reading-order traversal. No extraction from serialized or displayed text.
export async function exportPdfText(ast:Ast,selection:unknown,format:unknown,options:Options,order:unknown='reading',nativeOnly:unknown=false){
  if(format!=='structured'&&format!=='plain')throw new RangeError('不支持的 PDF 文字导出格式');
  if((order!=='reading'&&order!=='drawing'&&order!=='geometry')||typeof nativeOnly!=='boolean')
    throw new RangeError('PDF 文字顺序或来源无效');
  const requested=selection??Array.from({length:ast.pages.length},(_,index)=>index+1);
  if(!numbers(requested)||!requested.length||
     requested.some(page=>!Number.isSafeInteger(page)||page<1||page>ast.pages.length))throw new RangeError('PDF 文字导出页码无效');
  const selected=[...new Set<number>(requested)].sort((a,b)=>a-b);
  const pages:Fields[]=[],skipped:Fields[]=[],unresolved:Fields[]=[];
  let bytes=0;
  for(const page of selected){
    if(pages.length||skipped.length)await new Promise<void>(resolve=>setImmediate(resolve));
    options.signal?.throwIfAborted();
    const result=readPdfSemanticAst(ast,{scope:'text',page,order,...(nativeOnly?{sourceType:'native'}:{}),glyphDetails:format==='structured'},
      {...options,readOnly:true,exportText:format});
    if(!('items' in result))throw new Error('PDF 文字导出没有返回页数据。');
    const data=rows(result.items)[0];
    const area=result.coverage?.[0];
    if(!data||!result.complete){
      skipped.push({page,pageId:pdfPageAt(ast.pages,page).meta.nodeId,area,reason:result.errors?.[0]?.reason??'page-incomplete'});
      continue;
    }
    const issues:Fields[]=[];
    if(!data.text&&data.images)issues.push({code:'image-without-text',count:data.images});
    for(const diagnostic of rows(result.contentDiagnostics))issues.push(diagnostic);
    for(const warning of rows(data.tableWarnings))issues.push(warning);
    for(const span of rows(data.spans)){
      const anchor={start:span.start,end:span.end,rect:span.rect,selection:span.selection};
      if(!span.selection&&!rows(span.nativeSources).length)issues.push({...anchor,code:'no-source-anchor'});
      if(!rows(span.glyphs).length&&!rows(span.clusters).length)issues.push({...anchor,code:'no-direct-glyph-map'});
      if(String(span.text).includes('\ufffd'))issues.push({...anchor,code:'unmapped-characters'});
    }
    if(issues.length)unresolved.push({page,pageId:data.pageId,issues});
    const record={...data,area,empty:result.emptyPages?.includes(page)};
    bytes+=Buffer.byteLength(JSON.stringify([record,issues]));
    if(bytes>maxBytes)throw new RangeError('文字及定位数据超过 48 MiB，请分批选择 PDF 页码。');
    pages.push(record);
  }
  options.signal?.throwIfAborted();
  if(format==='structured'){
    const regions=new Map<string,unknown>();
    const emit=paragraphRegions(false,block=>{regions.set(block.id,block.region);return true},new Map<number, Map<string, { level: number; bookmark?: string; }>>());
    for(const data of pages){
      const area=object(data.area);
      const blocks=rows(data.paragraphs).map(row=>({...readBlock(row),id:data.page+'/'+String(row.id)}));
      emit({page:Number(data.page),pageId:String(data.pageId),width:Number(area.width),height:Number(area.height),
        blocks:blocks});
    }
    emit();
    for(const data of pages)for(const block of rows(data.paragraphs))block.region=regions.get(data.page+'/'+String(block.id));
  }
  return {schema:'mokrew.pdf.text/1',format,documentId:ast.documentId,revision:ast.revision,sourceDigest:ast.source.digest,
    offsetUnit:'utf16',order,...(nativeOnly?{sourceType:'native'}:{}),selected,pages,skipped,unresolved,complete:!skipped.length&&!unresolved.length};
}
